import openpyxl
import os
import mysql.connector
import sys

client = sys.argv[1]

conn = mysql.connector.connect(
    host="localhost",
    user="root",
    password="",
    database="files"
)

cursor = conn.cursor()

cursor.execute("SELECT * FROM donnees_signaletiques WHERE client= %s", (client,))

resultats = cursor.fetchall()
nom, references, sigle, identifiant, adresse, bp, date, duree, preparateur, auditeur, monnaie = resultats[0][1:]
# Fermer la connexion
cursor.close()
conn.close()



def debut(page):
    for i in range(1,lignes):
        try :
            int(page['A' + str(i)].value)
        except:
            continue
        return i


def ajouter_des_0(page,start):
    for i in range(start,lignes+1):
        for j in ['C','D','E','F','G','H']:
            if page[j+str(i)].value == None:
                page[j+str(i)] = 0


wb = openpyxl.load_workbook('C:\laragon\www\projet_christian/balances\BalanceN_'+str(client)+'.xlsx')
wb2 = openpyxl.load_workbook('C:\laragon\www\projet_christian/balances\BalanceN-1_'+str(client)+'.xlsx')
mqt = openpyxl.load_workbook('C:\laragon\www\projet_christian\compte de resultat.xlsx')
ws = wb.active
ws2 = wb2.active
maquette = mqt.active
lignes = ws.max_row
start = debut(ws)
start2 = debut(ws2)
ajouter_des_0(ws,start)
ajouter_des_0(ws2,start2)

def etablir_compte(page, col,start):
    for i in range(start,lignes+1):
        compte = str(page['A'+str(i)].value)
        debit = int(page['G' + str(i)].value)
        credit = int(page['H' + str(i)].value)
        match compte[0:3]:
            case '601':
                maquette[col + '8'] = maquette[col + '8'].value - debit
                print(compte)
            case '602':
                maquette[col + '20'] = maquette[col + '20'].value - debit
                print(compte)
            case '604'|'605'|'608':
                maquette[col + '22'] = maquette[col + '22'].value - debit
                print(compte)
            case '681'|'691':
                maquette[col + '32'] = maquette[col + '32'].value - debit
                print(compte)
            case '697':
                maquette[col + '38'] = maquette[col + '38'].value - debit
                print(compte)
            case '701':
                maquette[col+'7'] = maquette[col+'7'].value + credit
                print(compte)
            case '702'|'703'|'704':
                maquette[col + '11'] = maquette[col + '11'].value + credit
                print(compte)
            case '705'|'706':
                maquette[col + '12'] = maquette[col + '12'].value + credit
                print(compte)
            case '707':
                maquette[col + '13'] = maquette[col + '13'].value + credit
                print(compte)
            case '781':
                maquette[col + '19'] = maquette[col + '19'].value + credit
                print(compte)
            case '791'|'798'|'799':
                maquette[col + '31'] = maquette[col + '31'].value + credit
                print(compte)
            case '787':
                maquette[col + '36'] = maquette[col + '36'].value + credit
                print(compte)
            case '797':
                maquette[col + '35'] = maquette[col + '35'].value + credit
                print(compte)
        match compte[0:4]:
            case '6031':
                maquette[col + '9'] = maquette[col + '9'].value + credit
                maquette[col + '9'] = maquette[col + '9'].value - debit
                print(compte)
            case '6032':
                maquette[col + '21'] = maquette[col + '21'].value + credit
                maquette[col + '21'] = maquette[col + '21'].value - debit
                print(compte)
            case '6033':
                maquette[col + '23'] = maquette[col + '23'].value + credit
                maquette[col + '23'] = maquette[col + '23'].value - debit
                print(compte)

        match compte[0:2]:
            case '61':
                maquette[col + '24'] = maquette[col + '24'].value - debit
                print(compte)
            case '62'|'63':
                maquette[col + '25'] = maquette[col + '25'].value - debit
                print(compte)
            case '64':
                maquette[col + '26'] = maquette[col + '26'].value - debit
                print(compte)
            case '65':
                maquette[col + '27'] = maquette[col + '27'].value - debit
                print(compte)
            case '66':
                maquette[col + '29'] = maquette[col + '29'].value - debit
                print(compte)
            case '67':
                maquette[col + '37'] = maquette[col + '37'].value - debit
                print(compte)
            case '71':
                maquette[col + '17'] = maquette[col + '17'].value + credit
                print(compte)
            case '72':
                maquette[col + '16'] = maquette[col + '16'].value + credit
                print(compte)
            case '73':
                maquette[col + '15'] = maquette[col + '15'].value + credit
                print(compte)
            case '75':
                maquette[col + '18'] = maquette[col + '18'].value + credit
                print(compte)
            case '77':
                maquette[col + '34'] = maquette[col + '34'].value + credit
                print(compte)
            case '81':
                print(compte)
            case '82':
                maquette[col + '41'] = maquette[col + '41'].value + credit
                print(compte)
            case '83'|'85':
                maquette[col + '43'] = maquette[col + '43'].value - debit
                print(compte)
            case '84'|'86'|'88':
                maquette[col + '42'] = maquette[col + '42'].value + credit
                print(compte)
            case '87':
                maquette[col + '45'] = maquette[col + '45'].value - debit
                print(compte)
            case '89':
                maquette[col + '46'] = maquette[col + '46'].value - debit
                print(compte)

maquette['B2'] =  maquette['B2'].value + nom
maquette['B3'] = maquette['B3'].value + identifiant
maquette['C2'] = maquette['C2'].value + str(date)
maquette['C3'] = maquette['C3'].value + str(duree)

etablir_compte(ws,'G',start)
etablir_compte(ws2,'H',start2)
mqt.save('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')

os.startfile('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')
os.system("taskkill /f /im excel.exe")
wb3= openpyxl.load_workbook('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')
wb3.save('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')
mqt.close()
wb.close()
wb2.close()



