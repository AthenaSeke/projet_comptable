import openpyxl
import os, sys
import mysql.connector

client = 1
wbb = openpyxl.load_workbook('C:\laragon\www\projet_christian/balances\BalanceN_'+str(client)+'.xlsx')
wbb2 = openpyxl.load_workbook('C:\laragon\www\projet_christian/balances\BalanceN-1_'+str(client)+'.xlsx')
wb = openpyxl.load_workbook('C:\laragon\www\projet_christian\cycles.xlsx')
balance = wbb.active
balance2 = wbb2.active
lignes = balance.max_row
conn = mysql.connector.connect(
    host="localhost",
    user="root",
    password="",
    database="files"
)

cursor = conn.cursor()

cursor.execute("SELECT * FROM donnees_signaletiques")

resultats = cursor.fetchall()
nom, references, sigle, identifiant, adresse, bp, date, duree, preparateur, auditeur, monnaie = resultats[0][1:]
# Fermer la connexion
cursor.close()
conn.close()

def get_ligne(i,text,col, page):
    while i <= page.max_row:
        if page[col+str(i)].value == text or page[col+str(i)].value == str(text):
            return i
        else:
            i += 1


def debut(page):
    for i in range(1,lignes):
        try :
            int(page['A' + str(i)].value)
        except:
            continue
        return i

def debutbalance(page):
    for i in range(1,lignes):
        try :
            int(page['A' + str(i)].value)
        except:
            continue
        return i
def ajouter_des_0(page, start):
    for i in range(start,lignes+1):
        for j in ['C','D','E','F','G','H']:
            if page[j+str(i)].value == None :
                page[j+str(i)] = 0

start = debut(balance)
ws1 = wb["CP - PRC"]
ws2 = wb["Achats"]
ws3 = wb["Ventes"]
ws4 = wb["Drs & Crs divers"]
ws5 = wb["Immobilisations"]
ws6 = wb["Impots"]
ws7 = wb["Personnel"]
ws8 = wb["Stocks"]
ws9 = wb["Trésorerie"]
ajouter_des_0(balance, debutbalance(balance))
ajouter_des_0(balance2, debutbalance(balance2))
liste =[]
def etablir_cycles(balance,balance2):
    for i in range(start,lignes+1):
        if str(balance['A' + str(i)].value) not in liste:
            compte = str(balance['A' + str(i)].value)
            liste.append(compte)

            nom = balance['B'+str(i)].value
            try:
                ref = get_ligne(debutbalance(balance2),int(compte),'A',balance2)
                soldeN_1 = balance2['G' + str(ref)].value - balance2['H' + str(ref)].value
            except:
                soldeN_1 = balance['C' + str(i)].value - balance['D' + str(i)].value
            if balance == balance2:
                soldeN=0
            else:
                soldeN= balance['G' + str(i)].value - balance['H' + str(i)].value
            ecart = soldeN -soldeN_1
            if soldeN_1 ==0:
                pourcent =0
            else:
                pourcent = ((soldeN - soldeN_1)/soldeN_1)*100
            match compte[0:1]:
                case '3':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws8)
                    ws8.insert_rows(ligne)
                    ws8['B' + str(ligne)] = compte
                    ws8['D' + str(ligne)] = nom
                    ws8['G' + str(ligne)] = soldeN
                    ws8['H' + str(ligne)] = soldeN_1
                    ws8['I' + str(ligne)] = ecart
                    ws8['J' + str(ligne)] = pourcent
                case '5':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws9)
                    ws9.insert_rows(ligne)
                    ws9['B' + str(ligne)] = compte
                    ws9['D' + str(ligne)] = nom
                    ws9['G' + str(ligne)] = soldeN
                    ws9['H' + str(ligne)] = soldeN_1
                    ws9['I' + str(ligne)] = ecart
                    ws9['J' + str(ligne)] = pourcent

            match compte[0:2]:
                case '10'|'11'|'12'|'13'|'14'|'15':
                    ligne = get_ligne(14,'provisions pour risques et charges','B',ws1)
                    ws1.insert_rows(ligne)
                    ws1['B'+str(ligne)] = compte
                    ws1['D'+str(ligne)] = nom
                    ws1['G' + str(ligne)] = soldeN
                    ws1['H' + str(ligne)] = soldeN_1
                    ws1['I' + str(ligne)] = ecart
                    ws1['J' + str(ligne)] = pourcent
                case '16'|'17'|'18':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws9)
                    ws9.insert_rows(ligne)
                    ws9['B' + str(ligne)] = compte
                    ws9['D' + str(ligne)] = nom
                    ws9['G' + str(ligne)] = soldeN
                    ws9['H' + str(ligne)] = soldeN_1
                    ws9['I' + str(ligne)] = ecart
                    ws9['J' + str(ligne)] = pourcent
                case '19':
                    ligne = get_ligne(14,'TOTAUX : ', 'F', ws1)
                    ws1.insert_rows(ligne)
                    ws1['B' + str(ligne)] = compte
                    ws1['D' + str(ligne)] = nom
                    ws1['G' + str(ligne)] = soldeN
                    ws1['H' + str(ligne)] = soldeN_1
                    ws1['I' + str(ligne)] = ecart
                    ws1['J' + str(ligne)] = pourcent

                case '21':
                    ligne = get_ligne(14, 'Immobilisations corporelle', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '22'|'23'|'24':
                    ligne = get_ligne(14, 'Immobilisations financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '26'|'27':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '40':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws2)
                    ws2.insert_rows(ligne)
                    ws2['B' + str(ligne)] = compte
                    ws2['D' + str(ligne)] = nom
                    ws2['G' + str(ligne)] = soldeN
                    ws2['H' + str(ligne)] = soldeN_1
                    ws2['I' + str(ligne)] = ecart
                    ws2['J' + str(ligne)] = pourcent
                case '41':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I' + str(ligne)] = ecart
                    ws3['J' + str(ligne)] = pourcent
                case '42'|'43':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws7)
                    ws7.insert_rows(ligne)
                    ws7['B' + str(ligne)] = compte
                    ws7['D' + str(ligne)] = nom
                    ws7['G' + str(ligne)] = soldeN
                    ws7['H' + str(ligne)] = soldeN_1
                    ws7['I' + str(ligne)] = ecart
                    ws7['J' + str(ligne)] = pourcent
                case '44':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws6)
                    ws6.insert_rows(ligne)
                    ws6['B' + str(ligne)] = compte
                    ws6['D' + str(ligne)] = nom
                    ws6['G' + str(ligne)] = soldeN
                    ws6['H' + str(ligne)] = soldeN_1
                    ws6['I' + str(ligne)] = ecart
                    ws6['J' + str(ligne)] = pourcent
                case '45':
                    ligne = get_ligne(14, 'Compte transitoire', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent

                case '60'|'61'|'62'|'63':
                  if compte[0:3] != '603' and compte[0:3] != '631':
                      deb = get_ligne(14,'COMPTE DE RESULTAT','B',ws2)
                      ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws2)
                      ws2.insert_rows(ligne)
                      ws2['B' + str(ligne)] = compte
                      ws2['D' + str(ligne)] = nom
                      ws2['G' + str(ligne)] = soldeN
                      ws2['H' + str(ligne)] = soldeN_1
                      ws2['I' + str(ligne)] = ecart
                      ws2['J' + str(ligne)] = pourcent
                case '64'|'89':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws6)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws6)
                    ws6.insert_rows(ligne)
                    ws6['B' + str(ligne)] = compte
                    ws6['D' + str(ligne)] = nom
                    ws6['G' + str(ligne)] = soldeN
                    ws6['H' + str(ligne)] = soldeN_1
                    ws6['I' + str(ligne)] = ecart
                    ws6['J' + str(ligne)] = pourcent
                case '66':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws7)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws7)
                    ws7.insert_rows(ligne)
                    ws7['B' + str(ligne)] = compte
                    ws7['D' + str(ligne)] = nom
                    ws7['G' + str(ligne)] = soldeN
                    ws7['H' + str(ligne)] = soldeN_1
                    ws7['I' + str(ligne)] = ecart
                    ws7['J' + str(ligne)] = pourcent
                case '67'|'77':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws9)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws9)
                    ws9.insert_rows(ligne)
                    ws9['B' + str(ligne)] = compte
                    ws9['D' + str(ligne)] = nom
                    ws9['G' + str(ligne)] = soldeN
                    ws9['H' + str(ligne)] = soldeN_1
                    ws9['I' + str(ligne)] = ecart
                    ws9['J' + str(ligne)] = pourcent
                case '70':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws3)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I' + str(ligne)] = ecart
                    ws3['J' + str(ligne)] = pourcent
                case '72':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'Immobilisations  financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '73':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws8)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws8)
                    ws8.insert_rows(ligne)
                    ws8['B' + str(ligne)] = compte
                    ws8['D' + str(ligne)] = nom
                    ws8['G' + str(ligne)] = soldeN
                    ws8['H' + str(ligne)] = soldeN_1
                    ws8['I' + str(ligne)] = ecart
                    ws8['J' + str(ligne)] = pourcent
                case '75':
                    if compte[0:3]!='754':
                        deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws4)
                        ligne = get_ligne(deb, 'Opérations HAO (Hors activités ordinaires)', 'B', ws4)
                        ws4.insert_rows(ligne)
                        ws4['B' + str(ligne)] = compte
                        ws4['D' + str(ligne)] = nom
                        ws4['G' + str(ligne)] = soldeN
                        ws4['H' + str(ligne)] = soldeN_1
                        ws4['I' + str(ligne)] = ecart
                        ws4['J' + str(ligne)] = pourcent
                case '83'|'84'|'85'|'86'|'87'|'88':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws4)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent


            match compte[0:3]:
                case '185'|'471'|'472'|'473'|'474'|'476'|'477'|'495'|'497'|'499':
                    ligne = get_ligne(14, 'Compte transitoire', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '251'|'281'|'291':
                    ligne = get_ligne(14, 'Immobilisations corporelle', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '252'|'282'|'283'|'284'|'292'|'293'|'294'|'498':
                    ligne = get_ligne(14, 'Immobilisations financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '296'|'297':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '461'|'467':
                    ligne = get_ligne(14,'provisions pour risques et charges', 'B', ws1)
                    ws1.insert_rows(ligne)
                    ws1['B' + str(ligne)] = compte
                    ws1['D' + str(ligne)] = nom
                    ws1['G' + str(ligne)] = soldeN
                    ws1['H' + str(ligne)] = soldeN_1
                    ws1['I' + str(ligne)] = ecart
                    ws1['J' + str(ligne)] = pourcent
                case '462'|'463'|'465'|'466'|'496':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws9)
                    ws9.insert_rows(ligne)
                    ws9['B' + str(ligne)] = compte
                    ws9['D' + str(ligne)] = nom
                    ws9['G' + str(ligne)] = soldeN
                    ws9['H' + str(ligne)] = soldeN_1
                    ws9['I' + str(ligne)] = ecart
                    ws9['J' + str(ligne)] = pourcent
                case '475':
                    ligne = get_ligne(14, 'Ecart de conversion actif', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '478':
                    ligne = get_ligne(14, 'Ecart de conversion passif', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '479':
                    ligne = get_ligne(14, 'Operations', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '484'|'488':
                    ligne = get_ligne(14, 'Opérations HAO (Hors activités ordinaires)', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '490':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws2)
                    ws2.insert_rows(ligne)
                    ws2['B' + str(ligne)] = compte
                    ws2['D' + str(ligne)] = nom
                    ws2['G' + str(ligne)] = soldeN
                    ws2['H' + str(ligne)] = soldeN_1
                    ws2['I' + str(ligne)] = ecart
                    ws2['J' + str(ligne)] = pourcent
                case '491':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I' + str(ligne)] = ecart
                    ws3['J' + str(ligne)] = pourcent
                case '492'|'493':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws7)
                    ws7.insert_rows(ligne)
                    ws7['B' + str(ligne)] = compte
                    ws7['D' + str(ligne)] = nom
                    ws7['G' + str(ligne)] = soldeN
                    ws7['H' + str(ligne)] = soldeN_1
                    ws7['I' + str(ligne)] = ecart
                    ws7['J' + str(ligne)] = pourcent
                case '494':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws6)
                    ws6.insert_rows(ligne)
                    ws6['B' + str(ligne)] = compte
                    ws6['D' + str(ligne)] = nom
                    ws6['G' + str(ligne)] = soldeN
                    ws6['H' + str(ligne)] = soldeN_1
                    ws6['I' + str(ligne)] = ecart
                    ws6['J' + str(ligne)] = pourcent
                case '603':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws8)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws8)
                    ws8.insert_rows(ligne)
                    ws8['B' + str(ligne)] = compte
                    ws8['D' + str(ligne)] = nom
                    ws8['G' + str(ligne)] = soldeN
                    ws8['H' + str(ligne)] = soldeN_1
                    ws8['I' + str(ligne)] = ecart
                    ws8['J' + str(ligne)] = pourcent
                case '631'|'787'|'797':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws9)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws9)
                    ws9.insert_rows(ligne)
                    ws9['B' + str(ligne)] = compte
                    ws9['D' + str(ligne)] = nom
                    ws9['G' + str(ligne)] = soldeN
                    ws9['H' + str(ligne)] = soldeN_1
                    ws9['I' + str(ligne)] = ecart
                    ws9['J' + str(ligne)] = pourcent
                case '652'|'656'|'657'|'658'|'659'|'781':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws4)
                    ligne = get_ligne(deb, 'Opérations HAO (Hors activités ordinaires)', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '654':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws3)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I' + str(ligne)] = ecart
                    ws3['J' + str(ligne)] = pourcent
                case '754'|'781':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws3)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I' + str(ligne)] = ecart
                    ws3['J' + str(ligne)] = pourcent
                case '798'|'812'|'822':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'Immobilisations  financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '799':
                    deb = get_ligne(14,'COMPTE DE RESULTAT', 'B', ws1)
                    ligne = get_ligne(deb,'provisions pour risques et charges','B', ws1)
                    ws1.insert_rows(ligne)
                    ws1['B' + str(ligne)] = compte
                    ws1['D' + str(ligne)] = nom
                    ws1['G' + str(ligne)] = soldeN
                    ws1['H' + str(ligne)] = soldeN_1
                    ws1['I' + str(ligne)] = ecart
                    ws1['J' + str(ligne)] = pourcent

                case '811'|'821':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'Immobilisations corporelle', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '816'|'826':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent



            match compte[0:4]:
                case '2951'|'4811'|'4821'|'4851'|'4853':
                    ligne = get_ligne(14, 'Immobilisations corporelle', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '2952'|'4812'|'4816'|'4817'|'4818'|'4822'|'4852'|'4854'|'4855'|'4857'|'4858':
                    ligne = get_ligne(14, 'Immobilisations financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '4813':
                    ligne = get_ligne(14, 'TOTAUX : ', 'F', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '6511':
                    deb = get_ligne(14,"COMPTE DE RESULTAT","B",ws3)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws3)
                    ws3.insert_rows(ligne)
                    ws3['B' + str(ligne)] = compte
                    ws3['D' + str(ligne)] = nom
                    ws3['G' + str(ligne)] = soldeN
                    ws3['H' + str(ligne)] = soldeN_1
                    ws3['I'+str(ligne)] = ecart
                    ws3['J'+str(ligne)] = pourcent
                case '6515'|'7911':
                    deb = get_ligne(14, "COMPTE DE RESULTAT", "B", ws4)
                    ligne = get_ligne(deb, 'Opérations HAO (Hors activités ordinaires)', 'B', ws4)
                    ws4.insert_rows(ligne)
                    ws4['B' + str(ligne)] = compte
                    ws4['D' + str(ligne)] = nom
                    ws4['G' + str(ligne)] = soldeN
                    ws4['H' + str(ligne)] = soldeN_1
                    ws4['I' + str(ligne)] = ecart
                    ws4['J' + str(ligne)] = pourcent
                case '6812'|'6913':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'Immobilisations corporelle', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '6813'|'6914':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'Immobilisations financiere', 'B', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent
                case '6911'|'6971':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws1)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws1)
                    ws1['B' + str(ligne)] = compte
                    ws1['D' + str(ligne)] = nom
                    ws1['G' + str(ligne)] = soldeN
                    ws1['H' + str(ligne )] = soldeN_1
                    ws1['I' + str(ligne)] = ecart
                    ws1['J' + str(ligne)] = pourcent

                case '6972':
                    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws5)
                    ligne = get_ligne(deb, 'TOTAUX : ', 'F', ws5)
                    ws5.insert_rows(ligne)
                    ws5['B' + str(ligne)] = compte
                    ws5['D' + str(ligne)] = nom
                    ws5['G' + str(ligne)] = soldeN
                    ws5['H' + str(ligne)] = soldeN_1
                    ws5['I' + str(ligne)] = ecart
                    ws5['J' + str(ligne)] = pourcent


def calculs(ws1):
    "POUR CP-PRC"
    fin = get_ligne(14,'TOTAUX : ','F',ws1)
    for i in range (14,fin):
        try:
            int(ws1['G'+str(i)].value)
            ws1['G'+str(fin)].value = ws1['G'+str(fin)].value + int(ws1['G'+str(i)].value)
            ws1['H' + str(fin)].value = ws1['H' + str(fin)].value + ws1['H' + str(i)].value
            ws1['I' + str(fin)].value = ws1['I' + str(fin)].value + ws1['I' + str(i)].value
            ws1['J' + str(fin)].value =  ws1['J' + str(fin)].value + ws1['J' + str(i)].value
        except:
            continue
    deb = get_ligne(14, 'COMPTE DE RESULTAT', 'B', ws1)
    fin2 = get_ligne(deb,'TOTAUX : ', 'F', ws1)
    for i in range (fin+4,fin2):
        try:
            int(ws1['G' + str(i)].value)
            ws1['G' + str(fin2)].value =  ws1['G' + str(fin2)].value + ws1['G' + str(i)].value
            ws1['H' + str(fin2)].value = ws1['H' + str(fin2)].value  + ws1['H' + str(i)].value
            ws1['I' + str(fin2)].value = ws1['I' + str(fin2)].value + ws1['I' + str(i)].value
            ws1['J' + str(fin2)].value = ws1['J' + str(fin2)].value + ws1['J' + str(i)].value
        except:
            continue

etablir_cycles(balance,balance2)
etablir_cycles(balance2,balance2)
for i in [ws1,ws2,ws3,ws4,ws5,ws6,ws7,ws8,ws9]:
    calculs(i)

wb.save('C:/laragon/www/projet_christian/site web/fichiers/cycles_final'+str(client)+'.xlsx')

os.startfile('C:/laragon/www/projet_christian/site web/fichiers/cycles_final'+str(client)+'.xlsx')
os.system("taskkill /f /im excel.exe")
wb3= openpyxl.load_workbook('C:/laragon/www/projet_christian/site web/fichiers/cycles_final'+str(client)+'.xlsx')
wb3.save('C:/laragon/www/projet_christian/site web/fichiers/cycles_final'+str(client)+'.xlsx')
wb.close()
