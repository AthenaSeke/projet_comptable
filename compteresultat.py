# compteresultat.py : génère le compte de résultat d'un client.  Usage : python3 compteresultat.py <client>
import openpyxl
import mysql.connector
import sys

# Identifiants MySQL : lus dans l'environnement ou dans le fichier .env (hors du code, jamais publié)
import os
try:
    from dotenv import load_dotenv
    load_dotenv("/home/AthenaBidias/.env")
except ImportError:
    pass

client = sys.argv[1]

conn = mysql.connector.connect(
    host=os.environ["DB_HOST"],
    user=os.environ["DB_USER"],
    password=os.environ["DB_PASSWORD"],
    database=os.environ["DB_NAME"]
)


cursor = conn.cursor()

cursor.execute("SELECT * FROM donnees_signaletiques WHERE client= %s", (client,))

resultats = cursor.fetchall()
try :
    nom, references, sigle, identifiant, adresse, bp, date, duree, preparateur, auditeur, monnaie = resultats[0][1:]
except:
    nom, references, sigle, identifiant, adresse, bp, date, duree, preparateur, auditeur, monnaie = "","","","","","","0/0/0",0,"","",""
# Fermer la connexion
cursor.close()
conn.close()

# Première ligne >= i dont la colonne `col` vaut `text`
def get_ligne(i,text,col, page):
    while i <= page.max_row:
        if str(page[col+str(i)].value) == text:
            return i
        else:
            i += 1
    return None


def debut(page,lignes):
    for i in range(1,lignes):
        try :
            int(page['A' + str(i)].value)
        except:
            continue
        return i


def ajouter_des_0(page,start,lignes):
    for i in range(start,lignes+1):
        for j in ['C','D','E','F','G','H']:
            try:
                int(page[j+str(i)].value)
            except:
                page[j+str(i)] = 0


def ajouter_des_0_resultat(page,start,lignes):
    for i in range(start,lignes+1):
        for j in ['G','H']:
            try:
                int(page[j+str(i)].value)
            except:
                page[j+str(i)] = 0

try:
    wb = openpyxl.load_workbook('/home/AthenaBidias/balances/BalanceN_'+str(client)+'.xlsx')
except:
        wb = openpyxl.load_workbook('/home/AthenaBidias/balances/BalanceN_'+str(client)+'_converted.xlsx')
try:
    wb2 = openpyxl.load_workbook('/home/AthenaBidias/balances/BalanceN-1_'+str(client)+'.xlsx')
except:
        wb2 = openpyxl.load_workbook('/home/AthenaBidias/balances/BalanceN-1_'+str(client)+'_converted.xlsx')

mqt = openpyxl.load_workbook('/home/AthenaBidias/compte de resultat.xlsx')
ws = wb.active
ws2 = wb2.active
maquette = mqt.active
lignes1 = ws.max_row
lignes2 = ws2.max_row
start = debut(ws,lignes1)
start2 = debut(ws2,lignes2)
ajouter_des_0(ws,start,lignes1)
ajouter_des_0(ws2,start2,lignes2)
ajouter_des_0_resultat(maquette,7,48)


comptes={}
comptes_N=[]
comptes_N1 = []
for i in range(start, lignes1+1):
    comptes[str(ws['A'+str(i)].value)]=[i]
    comptes_N.append(str(ws['A'+str(i)].value))
for i in range(start2, lignes2+1):
    compte = str(ws2['A'+str(i)].value)
    comptes_N1.append(compte)
    if compte not in comptes:
        comptes[compte]=[i]
    elif compte in comptes_N and compte[:1] in tuple('0123456789') and int(compte[0])>=6:
        comptes[compte].append(i)


# Pour chaque compte de classe 6 à 8, ajoute son solde (crédit - débit) à la ligne du compte de résultat.
# Colonne G = exercice N, colonne H = exercice N-1.
def etablir_compte():
    for compte in comptes.keys():
        if compte[:1] not in tuple('0123456789'):
            continue  # ligne de total, texte ou ligne vide : ce n'est pas un compte
        if compte in comptes_N:
            if int(compte[0])>=6 and compte not in comptes_N1 :
                i = comptes[compte][0]
                debitN = int(ws['G' + str(i)].value)
                creditN = int(ws['H' + str(i)].value)
                debitN1 = int(ws['C' + str(i)].value)
                creditN1 = int(ws['D' + str(i)].value)

            elif int(compte[0])<6:
                i = comptes[compte][0]
                debitN = int(ws['G' + str(i)].value)
                creditN = int(ws['H' + str(i)].value)
                debitN1 = int(ws['C' + str(i)].value)
                creditN1 = int(ws['D' + str(i)].value)
            else :
                i = comptes[compte][0]
                j = comptes[compte][1]
                debitN = int(ws['G' + str(i)].value)
                creditN = int(ws['H' + str(i)].value)
                debitN1 = int(ws2['G' + str(j)].value)
                creditN1 = int(ws2['H' + str(j)].value)

            match compte[0:3]:
                case '601':
                    maquette['G' + '8'] = maquette['G' + '8'].value - debitN
                    maquette['H' + '8'] = maquette['H' + '8'].value - debitN1
                    maquette['G' + '8'] = maquette['G' + '8'].value + creditN
                    maquette['H' + '8'] = maquette['H' + '8'].value + creditN1
                    print(compte)
                case '602':
                    maquette['G' + '20'] = maquette['G' + '20'].value - debitN
                    maquette['H' + '20'] = maquette['H' + '20'].value - debitN1
                    maquette['G' + '20'] = maquette['G' + '20'].value + creditN
                    maquette['H' + '20'] = maquette['H' + '20'].value + creditN1
                    print(compte)
                case '604'|'605'|'608':
                    maquette['G' + '22'] = maquette['G' + '22'].value - debitN
                    maquette['H' + '22'] = maquette['H' + '22'].value - debitN1
                    maquette['G' + '22'] = maquette['G' + '22'].value + creditN
                    maquette['H' + '22'] = maquette['H' + '22'].value + creditN1
                    print(compte)
                case '681'|'691':
                    maquette['G' + '32'] = maquette['G' + '32'].value - debitN
                    maquette['H' + '32'] = maquette['H' + '32'].value - debitN1
                    maquette['G' + '32'] = maquette['G' + '32'].value + creditN
                    maquette['H' + '32'] = maquette['H' + '32'].value + creditN1
                    print(compte)
                case '697':
                    maquette['G' + '38'] = maquette['G' + '38'].value - debitN
                    maquette['H' + '38'] = maquette['H' + '38'].value - debitN1
                    maquette['G' + '38'] = maquette['G' + '38'].value + creditN
                    maquette['H' + '38'] = maquette['H' + '38'].value + creditN1
                    print(compte)
                case '701':
                    maquette['G' + '7'] = maquette['G' + '7'].value - debitN
                    maquette['H' + '7'] = maquette['H' + '7'].value - debitN1
                    maquette['G' + '7'] = maquette['G' + '7'].value + creditN
                    maquette['H' + '7'] = maquette['H' + '7'].value + creditN1
                    print(compte)
                case '702'|'703'|'704':
                    maquette['G' + '11'] = maquette['G' + '11'].value - debitN
                    maquette['H' + '11'] = maquette['H' + '11'].value - debitN1
                    maquette['G' + '11'] = maquette['G' + '11'].value + creditN
                    maquette['H' + '11'] = maquette['H' + '11'].value + creditN1
                    print(compte)
                case '705'|'706':
                    maquette['G' + '12'] = maquette['G' + '12'].value - debitN
                    maquette['H' + '12'] = maquette['H' + '12'].value - debitN1
                    maquette['G' + '12'] = maquette['G' + '12'].value + creditN
                    maquette['H' + '12'] = maquette['H' + '12'].value + creditN1
                    print(compte)
                case '707':
                    maquette['G' + '13'] = maquette['G' + '13'].value - debitN
                    maquette['H' + '13'] = maquette['H' + '13'].value - debitN1
                    maquette['G' + '13'] = maquette['G' + '13'].value + creditN
                    maquette['H' + '13'] = maquette['H' + '13'].value + creditN1
                    print(compte)
                case '781':
                    maquette['G' + '19'] = maquette['G' + '19'].value - debitN
                    maquette['H' + '19'] = maquette['H' + '19'].value - debitN1
                    maquette['G' + '19'] = maquette['G' + '19'].value + creditN
                    maquette['H' + '19'] = maquette['H' + '19'].value + creditN1
                    print(compte)
                case '791'|'798'|'799':
                    maquette['G' + '31'] = maquette['G' + '31'].value - debitN
                    maquette['H' + '31'] = maquette['H' + '31'].value - debitN1
                    maquette['G' + '31'] = maquette['G' + '31'].value + creditN
                    maquette['H' + '31'] = maquette['H' + '31'].value + creditN1
                    print(compte)
                case '787':
                    maquette['G' + '36'] = maquette['G' + '36'].value - debitN
                    maquette['H' + '36'] = maquette['H' + '36'].value - debitN1
                    maquette['G' + '36'] = maquette['G' + '36'].value + creditN
                    maquette['H' + '36'] = maquette['H' + '36'].value + creditN1
                    print(compte)
                case '797':
                    maquette['G' + '35'] = maquette['G' + '35'].value - debitN
                    maquette['H' + '35'] = maquette['H' + '35'].value - debitN1
                    maquette['G' + '35'] = maquette['G' + '35'].value + creditN
                    maquette['H' + '35'] = maquette['H' + '35'].value + creditN1
                    print(compte)
            match compte[0:4]:
                case '6031':
                    maquette['G' + '9'] = maquette['G' + '9'].value + creditN
                    maquette['G' + '9'] = maquette['G' + '9'].value - debitN
                    maquette['H' + '9'] = maquette['H' + '9'].value + creditN1
                    maquette['H' + '9'] = maquette['H' + '9'].value - debitN1
                    print(compte)
                case '6032':
                    maquette['G' + '21'] = maquette['G' + '21'].value + creditN
                    maquette['G' + '21'] = maquette['G' + '21'].value - debitN
                    maquette['H' + '21'] = maquette['H' + '21'].value + creditN1
                    maquette['H' + '21'] = maquette['H' + '21'].value - debitN1
                    print(compte)
                case '6033':
                    maquette['G' + '23'] = maquette['G' + '23'].value + creditN
                    maquette['G' + '23'] = maquette['G' + '23'].value - debitN
                    maquette['H' + '23'] = maquette['H' + '23'].value + creditN1
                    maquette['H' + '23'] = maquette['H' + '23'].value - debitN1
                    print(compte)

            match compte[0:2]:
                case '61':
                    maquette['G' + '24'] = maquette['G' + '24'].value - debitN
                    maquette['H' + '24'] = maquette['H' + '24'].value - debitN1
                    maquette['G' + '24'] = maquette['G' + '24'].value + creditN
                    maquette['H' + '24'] = maquette['H' + '24'].value + creditN1
                    print(compte)
                case '62'|'63':
                    maquette['G' + '25'] = maquette['G' + '25'].value - debitN
                    maquette['H' + '25'] = maquette['H' + '25'].value - debitN1
                    maquette['G' + '25'] = maquette['G' + '25'].value + creditN
                    maquette['H' + '25'] = maquette['H' + '25'].value + creditN1
                    print(compte)
                case '64':
                    maquette['G' + '26'] = maquette['G' + '26'].value - debitN
                    maquette['H' + '26'] = maquette['H' + '26'].value - debitN1
                    maquette['G' + '26'] = maquette['G' + '26'].value + creditN
                    maquette['H' + '26'] = maquette['H' + '26'].value + creditN1
                    print(compte)
                case '65':
                    maquette['G' + '27'] = maquette['G' + '27'].value - debitN
                    maquette['H' + '27'] = maquette['H' + '27'].value - debitN1
                    maquette['G' + '27'] = maquette['G' + '27'].value + creditN
                    maquette['H' + '27'] = maquette['H' + '27'].value + creditN1
                    print(compte)
                case '66':
                    maquette['G' + '29'] = maquette['G' + '29'].value - debitN
                    maquette['H' + '29'] = maquette['H' + '29'].value - debitN1
                    maquette['G' + '29'] = maquette['G' + '29'].value + creditN
                    maquette['H' + '29'] = maquette['H' + '29'].value + creditN1
                    print(compte, creditN)
                case '67':
                    maquette['G' + '37'] = maquette['G' + '37'].value - debitN
                    maquette['H' + '37'] = maquette['H' + '37'].value - debitN1
                    maquette['G' + '37'] = maquette['G' + '37'].value + creditN
                    maquette['H' + '37'] = maquette['H' + '37'].value + creditN1
                    print(compte)
                case '71':
                    maquette['G' + '17'] = maquette['G' + '17'].value - debitN
                    maquette['H' + '17'] = maquette['H' + '17'].value - debitN1
                    maquette['G' + '17'] = maquette['G' + '17'].value + creditN
                    maquette['H' + '17'] = maquette['H' + '17'].value + creditN1
                    print(compte)
                    print(creditN, creditN1)
                case '72':
                    maquette['G' + '16'] = maquette['G' + '16'].value - debitN
                    maquette['H' + '16'] = maquette['H' + '16'].value - debitN1
                    maquette['G' + '16'] = maquette['G' + '16'].value + creditN
                    maquette['H' + '16'] = maquette['H' + '16'].value + creditN1
                    print(compte)
                case '73':
                    maquette['G' + '15'] = maquette['G' + '15'].value - debitN
                    maquette['H' + '15'] = maquette['H' + '15'].value - debitN1
                    maquette['G' + '15'] = maquette['G' + '15'].value + creditN
                    maquette['H' + '15'] = maquette['H' + '15'].value + creditN1
                    print(compte)
                case '75':
                    maquette['G' + '18'] = maquette['G' + '18'].value - debitN
                    maquette['H' + '18'] = maquette['H' + '18'].value - debitN1
                    maquette['G' + '18'] = maquette['G' + '18'].value + creditN
                    maquette['H' + '18'] = maquette['H' + '18'].value + creditN1
                    print(compte)
                case '77':
                    maquette['G' + '34'] = maquette['G' + '34'].value - debitN
                    maquette['H' + '34'] = maquette['H' + '34'].value - debitN1
                    maquette['G' + '34'] = maquette['G' + '34'].value + creditN
                    maquette['H' + '34'] = maquette['H' + '34'].value + creditN1
                    print(compte)
                case '81':
                    maquette['G' + '43'] = maquette['G' + '43'].value - debitN
                    maquette['H' + '43'] = maquette['H' + '43'].value - debitN1
                    maquette['G' + '43'] = maquette['G' + '43'].value + creditN
                    maquette['H' + '43'] = maquette['H' + '43'].value + creditN1
                    print(compte)
                case '82':
                    maquette['G' + '41'] = maquette['G' + '41'].value - debitN
                    maquette['H' + '41'] = maquette['H' + '41'].value - debitN1
                    maquette['G' + '41'] = maquette['G' + '41'].value + creditN
                    maquette['H' + '41'] = maquette['H' + '41'].value + creditN1
                    print(compte)
                case '83'|'85':
                    maquette['G' + '44'] = maquette['G' + '44'].value - debitN
                    maquette['H' + '44'] = maquette['H' + '44'].value - debitN1
                    maquette['G' + '44'] = maquette['G' + '44'].value + creditN
                    maquette['H' + '44'] = maquette['H' + '44'].value + creditN1
                    print(compte)
                case '84'|'86'|'88':
                    maquette['G' + '42'] = maquette['G' + '42'].value - debitN
                    maquette['H' + '42'] = maquette['H' + '42'].value - debitN1
                    maquette['G' + '42'] = maquette['G' + '42'].value + creditN
                    maquette['H' + '42'] = maquette['H' + '42'].value + creditN1
                    print(compte)
                case '87':
                    maquette['G' + '46'] = maquette['G' + '46'].value - debitN
                    maquette['H' + '46'] = maquette['H' + '46'].value - debitN1
                    maquette['G' + '46'] = maquette['G' + '46'].value + creditN
                    maquette['H' + '46'] = maquette['H' + '46'].value + creditN1
                    print(compte)
                case '89':
                    maquette['G' + '47'] = maquette['G' + '47'].value - debitN
                    maquette['H' + '47'] = maquette['H' + '47'].value - debitN1
                    maquette['G' + '47'] = maquette['G' + '47'].value + creditN
                    maquette['H' + '47'] = maquette['H' + '47'].value + creditN1
                    print(compte)

        else:
            i = comptes[compte][0]
            debitN = 0
            creditN = 0
            debitN1 = int(ws2['G' + str(i)].value)
            creditN1 = int(ws2['H' + str(i)].value)
            match compte[0:3]:
                case '601':
                    maquette['G' + '8'] = maquette['G' + '8'].value - debitN
                    maquette['H' + '8'] = maquette['H' + '8'].value - debitN1
                    maquette['G' + '8'] = maquette['G' + '8'].value + creditN
                    maquette['H' + '8'] = maquette['H' + '8'].value + creditN1
                    print(compte)
                case '602':
                    maquette['G' + '20'] = maquette['G' + '20'].value - debitN
                    maquette['H' + '20'] = maquette['H' + '20'].value - debitN1
                    maquette['G' + '20'] = maquette['G' + '20'].value + creditN
                    maquette['H' + '20'] = maquette['H' + '20'].value + creditN1
                    print(compte)
                case '604'|'605'|'608':
                    maquette['G' + '22'] = maquette['G' + '22'].value - debitN
                    maquette['H' + '22'] = maquette['H' + '22'].value - debitN1
                    maquette['G' + '22'] = maquette['G' + '22'].value + creditN
                    maquette['H' + '22'] = maquette['H' + '22'].value + creditN1
                    print(compte)
                case '681'|'691':
                    maquette['G' + '32'] = maquette['G' + '32'].value - debitN
                    maquette['H' + '32'] = maquette['H' + '32'].value - debitN1
                    maquette['G' + '32'] = maquette['G' + '32'].value + creditN
                    maquette['H' + '32'] = maquette['H' + '32'].value + creditN1
                    print(compte)
                case '697':
                    maquette['G' + '38'] = maquette['G' + '38'].value - debitN
                    maquette['H' + '38'] = maquette['H' + '38'].value - debitN1
                    maquette['G' + '38'] = maquette['G' + '38'].value + creditN
                    maquette['H' + '38'] = maquette['H' + '38'].value + creditN1
                    print(compte)
                case '701':
                    maquette['G' + '7'] = maquette['G' + '7'].value - debitN
                    maquette['H' + '7'] = maquette['H' + '7'].value - debitN1
                    maquette['G' + '7'] = maquette['G' + '7'].value + creditN
                    maquette['H' + '7'] = maquette['H' + '7'].value + creditN1
                    print(compte)
                case '702'|'703'|'704':
                    maquette['G' + '11'] = maquette['G' + '11'].value - debitN
                    maquette['H' + '11'] = maquette['H' + '11'].value - debitN1
                    maquette['G' + '11'] = maquette['G' + '11'].value + creditN
                    maquette['H' + '11'] = maquette['H' + '11'].value + creditN1
                    print(compte)
                case '705'|'706':
                    maquette['G' + '12'] = maquette['G' + '12'].value - debitN
                    maquette['H' + '12'] = maquette['H' + '12'].value - debitN1
                    maquette['G' + '12'] = maquette['G' + '12'].value + creditN
                    maquette['H' + '12'] = maquette['H' + '12'].value + creditN1
                    print(compte)
                case '707':
                    maquette['G' + '13'] = maquette['G' + '13'].value - debitN
                    maquette['H' + '13'] = maquette['H' + '13'].value - debitN1
                    maquette['G' + '13'] = maquette['G' + '13'].value + creditN
                    maquette['H' + '13'] = maquette['H' + '13'].value + creditN1
                    print(compte)
                case '781':
                    maquette['G' + '19'] = maquette['G' + '19'].value - debitN
                    maquette['H' + '19'] = maquette['H' + '19'].value - debitN1
                    maquette['G' + '19'] = maquette['G' + '19'].value + creditN
                    maquette['H' + '19'] = maquette['H' + '19'].value + creditN1
                    print(compte)
                case '791'|'798'|'799':
                    maquette['G' + '31'] = maquette['G' + '31'].value - debitN
                    maquette['H' + '31'] = maquette['H' + '31'].value - debitN1
                    maquette['G' + '31'] = maquette['G' + '31'].value + creditN
                    maquette['H' + '31'] = maquette['H' + '31'].value + creditN1
                    print(compte)
                case '787':
                    maquette['G' + '36'] = maquette['G' + '36'].value - debitN
                    maquette['H' + '36'] = maquette['H' + '36'].value - debitN1
                    maquette['G' + '36'] = maquette['G' + '36'].value + creditN
                    maquette['H' + '36'] = maquette['H' + '36'].value + creditN1
                    print(compte)
                case '797':
                    maquette['G' + '35'] = maquette['G' + '35'].value - debitN
                    maquette['H' + '35'] = maquette['H' + '35'].value - debitN1
                    maquette['G' + '35'] = maquette['G' + '35'].value + creditN
                    maquette['H' + '35'] = maquette['H' + '35'].value + creditN1
                    print(compte)
            match compte[0:4]:
                case '6031':
                    maquette['G' + '9'] = maquette['G' + '9'].value + creditN
                    maquette['G' + '9'] = maquette['G' + '9'].value - debitN
                    maquette['H' + '9'] = maquette['H' + '9'].value + creditN1
                    maquette['H' + '9'] = maquette['H' + '9'].value - debitN1
                    print(compte)
                case '6032':
                    maquette['G' + '21'] = maquette['G' + '21'].value + creditN
                    maquette['G' + '21'] = maquette['G' + '21'].value - debitN
                    maquette['H' + '21'] = maquette['H' + '21'].value + creditN1
                    maquette['H' + '21'] = maquette['H' + '21'].value - debitN1
                    print(compte)
                case '6033':
                    maquette['G' + '23'] = maquette['G' + '23'].value + creditN
                    maquette['G' + '23'] = maquette['G' + '23'].value - debitN
                    maquette['H' + '23'] = maquette['H' + '23'].value + creditN1
                    maquette['H' + '23'] = maquette['H' + '23'].value - debitN1
                    print(compte)

            match compte[0:2]:
                case '61':
                    maquette['G' + '24'] = maquette['G' + '24'].value - debitN
                    maquette['H' + '24'] = maquette['H' + '24'].value - debitN1
                    maquette['G' + '24'] = maquette['G' + '24'].value + creditN
                    maquette['H' + '24'] = maquette['H' + '24'].value + creditN1
                    print(compte)
                case '62'|'63':
                    maquette['G' + '25'] = maquette['G' + '25'].value - debitN
                    maquette['H' + '25'] = maquette['H' + '25'].value - debitN1
                    maquette['G' + '25'] = maquette['G' + '25'].value + creditN
                    maquette['H' + '25'] = maquette['H' + '25'].value + creditN1
                    print(compte)
                case '64':
                    maquette['G' + '26'] = maquette['G' + '26'].value - debitN
                    maquette['H' + '26'] = maquette['H' + '26'].value - debitN1
                    maquette['G' + '26'] = maquette['G' + '26'].value + creditN
                    maquette['H' + '26'] = maquette['H' + '26'].value + creditN1
                    print(compte)
                case '65':
                    maquette['G' + '27'] = maquette['G' + '27'].value - debitN
                    maquette['H' + '27'] = maquette['H' + '27'].value - debitN1
                    maquette['G' + '27'] = maquette['G' + '27'].value + creditN
                    maquette['H' + '27'] = maquette['H' + '27'].value + creditN1
                    print(compte)
                case '66':
                    maquette['G' + '29'] = maquette['G' + '29'].value - debitN
                    maquette['H' + '29'] = maquette['H' + '29'].value - debitN1
                    maquette['G' + '29'] = maquette['G' + '29'].value + creditN
                    maquette['H' + '29'] = maquette['H' + '29'].value + creditN1
                    print(compte, creditN)
                case '67':
                    maquette['G' + '37'] = maquette['G' + '37'].value - debitN
                    maquette['H' + '37'] = maquette['H' + '37'].value - debitN1
                    maquette['G' + '37'] = maquette['G' + '37'].value + creditN
                    maquette['H' + '37'] = maquette['H' + '37'].value + creditN1
                    print(compte)
                case '71':
                    maquette['G' + '17'] = maquette['G' + '17'].value - debitN
                    maquette['H' + '17'] = maquette['H' + '17'].value - debitN1
                    maquette['G' + '17'] = maquette['G' + '17'].value + creditN
                    maquette['H' + '17'] = maquette['H' + '17'].value + creditN1
                    print(compte)
                    print(creditN, creditN1)
                case '72':
                    maquette['G' + '16'] = maquette['G' + '16'].value - debitN
                    maquette['H' + '16'] = maquette['H' + '16'].value - debitN1
                    maquette['G' + '16'] = maquette['G' + '16'].value + creditN
                    maquette['H' + '16'] = maquette['H' + '16'].value + creditN1
                    print(compte)
                case '73':
                    maquette['G' + '15'] = maquette['G' + '15'].value - debitN
                    maquette['H' + '15'] = maquette['H' + '15'].value - debitN1
                    maquette['G' + '15'] = maquette['G' + '15'].value + creditN
                    maquette['H' + '15'] = maquette['H' + '15'].value + creditN1
                    print(compte)
                case '75':
                    maquette['G' + '18'] = maquette['G' + '18'].value - debitN
                    maquette['H' + '18'] = maquette['H' + '18'].value - debitN1
                    maquette['G' + '18'] = maquette['G' + '18'].value + creditN
                    maquette['H' + '18'] = maquette['H' + '18'].value + creditN1
                    print(compte)
                case '77':
                    maquette['G' + '34'] = maquette['G' + '34'].value - debitN
                    maquette['H' + '34'] = maquette['H' + '34'].value - debitN1
                    maquette['G' + '34'] = maquette['G' + '34'].value + creditN
                    maquette['H' + '34'] = maquette['H' + '34'].value + creditN1
                    print(compte)
                case '81':
                    maquette['G' + '43'] = maquette['G' + '43'].value - debitN
                    maquette['H' + '43'] = maquette['H' + '43'].value - debitN1
                    maquette['G' + '43'] = maquette['G' + '43'].value + creditN
                    maquette['H' + '43'] = maquette['H' + '43'].value + creditN1
                    print(compte)
                case '82':
                    maquette['G' + '41'] = maquette['G' + '41'].value - debitN
                    maquette['H' + '41'] = maquette['H' + '41'].value - debitN1
                    maquette['G' + '41'] = maquette['G' + '41'].value + creditN
                    maquette['H' + '41'] = maquette['H' + '41'].value + creditN1
                    print(compte)
                case '83'|'85':
                    maquette['G' + '44'] = maquette['G' + '44'].value - debitN
                    maquette['H' + '44'] = maquette['H' + '44'].value - debitN1
                    maquette['G' + '44'] = maquette['G' + '44'].value + creditN
                    maquette['H' + '44'] = maquette['H' + '44'].value + creditN1
                    print(compte)
                case '84'|'86'|'88':
                    maquette['G' + '42'] = maquette['G' + '42'].value - debitN
                    maquette['H' + '42'] = maquette['H' + '42'].value - debitN1
                    maquette['G' + '42'] = maquette['G' + '42'].value + creditN
                    maquette['H' + '42'] = maquette['H' + '42'].value + creditN1
                    print(compte)
                case '87':
                    maquette['G' + '46'] = maquette['G' + '46'].value - debitN
                    maquette['H' + '46'] = maquette['H' + '46'].value - debitN1
                    maquette['G' + '46'] = maquette['G' + '46'].value + creditN
                    maquette['H' + '46'] = maquette['H' + '46'].value + creditN1
                    print(compte)
                case '89':
                    maquette['G' + '47'] = maquette['G' + '47'].value - debitN
                    maquette['H' + '47'] = maquette['H' + '47'].value - debitN1
                    maquette['G' + '47'] = maquette['G' + '47'].value + creditN
                    maquette['H' + '47'] = maquette['H' + '47'].value + creditN1
                    print(compte)



etablir_compte()

maquette['B2'] =  maquette['B2'].value + nom
maquette['B3'] = maquette['B3'].value + identifiant
maquette['C2'] = maquette['C2'].value + str(date)
maquette['C3'] = maquette['C3'].value + str(duree)

maquette['G10']= maquette['G7'].value + maquette['G8'].value + maquette['G9'].value
maquette['H10']= maquette['H7'].value + maquette['H8'].value+ maquette['H9'].value

maquette['G14']= maquette['G11'].value + maquette['G12'].value + maquette['G13'].value + maquette['G7'].value
maquette['H14']= maquette['H11'].value + maquette['H12'].value+ maquette['H13'].value + maquette['H7'].value

for i in range(15,28):
    maquette['G28'] = maquette['G28'].value + maquette['G'+str(i)].value
    maquette['H28'] = maquette['H28'].value + maquette['H'+str(i)].value
for i in [14,8,9]:
    maquette['G28'] = maquette['G28'].value + maquette['G'+str(i)].value
    maquette['H28'] = maquette['H28'].value + maquette['H'+str(i)].value

maquette['G30']= maquette['G28'].value + maquette['G29'].value
maquette['H30']= maquette['H28'].value + maquette['H29'].value

maquette['G33']= maquette['G31'].value + maquette['G32'].value + maquette['G30'].value
maquette['H33']= maquette['H31'].value + maquette['H32'].value+ maquette['H30'].value

for i in range(34,39):
    maquette['G39'] = maquette['G39'].value + maquette['G'+str(i)].value
    maquette['H39'] = maquette['H39'].value + maquette['H'+str(i)].value

maquette['G40']= maquette['G33'].value + maquette['G39'].value
maquette['H40']= maquette['H33'].value + maquette['H39'].value

for i in range(41,45):
    maquette['G45'] = maquette['G45'].value + maquette['G'+str(i)].value
    maquette['H45'] = maquette['H45'].value + maquette['H'+str(i)].value

maquette['G48']= maquette['G40'].value + maquette['G45'].value + maquette['G46'].value + maquette['G47'].value
maquette['H48']= maquette['H40'].value + maquette['H45'].value+ maquette['H46'].value + maquette['H47'].value


mqt.save('/home/AthenaBidias/siteweb/static/resultat'+str(client)+'.xlsx')
wb3= openpyxl.load_workbook('/home/AthenaBidias/siteweb/static/resultat'+str(client)+'.xlsx')
wb3.save('/home/AthenaBidias/siteweb/static/resultat'+str(client)+'.xlsx')
mqt.close()
wb.close()
wb2.close()
wb3.close()



