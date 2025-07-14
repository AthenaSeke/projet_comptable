import openpyxl
import os
import xlwings as xw
import mysql.connector
import sys

client = sys.argv[1]
wb = openpyxl.load_workbook('C:\laragon\www\projet_christian/balances\BalanceN_'+str(client)+'.xlsx')
mqt = openpyxl.load_workbook('C:\laragon\www\projet_christian\maquette.xlsx')
ws = wb.active
maquette = mqt.active
lignes = ws.max_row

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


def ajouter_des_0(page, start):
    for i in range(start,lignes+1):
        for j in ['C','D','E','F','G','H']:
            if page[j+str(i)].value == None :
                page[j+str(i)] = 0


def etablir_le_bilan(page, start):
    for i in range(start,lignes+1):
        compte = str(page['A'+str(i)].value)
        soldeN_1 = abs(page['C'+str(i)].value - page['D'+str(i)].value)
        debitN_1 = page['C'+str(i)].value
        creditN_1 = page['D'+str(i)].value
        soldeN= abs(page['G'+str(i)].value - page['H'+str(i)].value)
        debitN = page['G' + str(i)].value
        creditN = page['H' + str(i)].value

        match compte[0:2]:
            case '14':
                maquette['L15'] = maquette['L15'].value + soldeN
                maquette['M15'] = maquette['M15'].value + soldeN_1
                print(compte)
            case '15':
                maquette['L16'] = maquette['L16'].value + soldeN
                maquette['M16'] = maquette['M16'].value + soldeN_1
                print(compte)
            case '16':
                maquette['L18'] = maquette['L18'].value + soldeN
                maquette['M18'] = maquette['M18'].value + soldeN_1
                print(compte)
            case '17':
                maquette['L19'] = maquette['L19'].value + soldeN
                maquette['M19'] = maquette['M19'].value + soldeN_1
                print(compte)
            case '19':
                maquette['L20'] = maquette['L20'].value + soldeN
                maquette['M20'] = maquette['M20'].value + soldeN_1
                print(compte)
            case '22':
                maquette['D13'] = maquette['D13'].value + soldeN
                maquette['G13'] = maquette['G13'].value + soldeN_1
                print(compte)
            case '24':
                if compte[0:3] != '245' and compte[0:4] != '2495':
                    maquette['D16'] = maquette['D16'].value + soldeN
                    maquette['G16'] = maquette['G16'].value + soldeN_1
                    print(compte)
            case '26':
                maquette['D20'] = maquette['D20'].value + soldeN
                maquette['G20'] = maquette['G20'].value + soldeN_1
                print(compte)
            case '27':
                print(compte)
                maquette['D21'] = maquette['D21'].value + soldeN
                maquette['G21'] = maquette['G21'].value + soldeN_1
            case '31' | '32' | '33' | '34' | '35' | '36' | '37' | '38':
                maquette['D24'] = maquette['D24'].value + soldeN
                maquette['G24'] = maquette['G24'].value + soldeN_1
                print(compte)
            case '39':
                maquette['E24'] = maquette['E24'].value + soldeN
                maquette['G24'] = maquette['G24'].value - soldeN_1
                print(compte)
            case '40':
                if compte[0:3] != '409':
                    maquette['L25'] = maquette['L25'].value + soldeN
                    maquette['M25'] = maquette['M25'].value + soldeN_1
                    print(compte)
            case '41':
                if compte[0:3] != '419':
                    maquette['D27'] = maquette['D27'].value + soldeN
                    maquette['G27'] = maquette['G27'].value + soldeN_1
                    print(compte)
            case '42' | '43' | '44' | '45' | '46' | '47':
                if compte[0:3] != '478':
                    if debitN - creditN > 0:
                        maquette['D28'] = maquette['D28'].value + soldeN
                    if debitN_1 - creditN_1 > 0:
                        maquette['G28'] = maquette['G28'].value + soldeN_1
                if compte[0:3] != '479' and compte[0:2] == '45' or compte[0:2] == '46' or compte[0:2] == '47':
                    if debitN - creditN < 0:
                        maquette['L27'] = maquette['L27'].value + soldeN
                    if debitN_1 - creditN_1 < 0:
                        maquette['M27'] = maquette['M27'].value + soldeN_1
                    print(compte)
                if compte[0:2] == '42' or compte[0:2] == '43' or compte[0:2] == '44':
                    if debitN - creditN < 0:
                        maquette['L26'] = maquette['L26'].value + soldeN
                    if debitN_1 - creditN_1 < 0:
                        maquette['M26'] = maquette['M26'].value + soldeN_1
                    print(compte)
                    print(compte)
            case '50':
                maquette['D30'] = maquette['D30'].value + soldeN
                maquette['G30'] = maquette['G30'].value + soldeN_1
            case '51':
                maquette['D31'] = maquette['D31'].value + soldeN
                maquette['G31'] = maquette['G31'].value + soldeN_1
            case '52' | '53' | '54' | '55' | '57':
                if compte[0:2] == '52' or compte[0:2] == '53':
                    maquette['L32'] = maquette['L32'].value + creditN
                    maquette['M32'] = maquette['M32'].value + creditN_1
                    print(compte)
                if debitN - creditN > 0:
                    maquette['D32'] = maquette['D32'].value + soldeN
                if debitN_1 - creditN_1 > 0:
                    maquette['G32'] = maquette['G32'].value + soldeN_1
                print(compte)

        match compte[0:3]:
            case '101'|'102'|'103'|'104':
                maquette['L7'] = maquette['L7'].value + soldeN
                maquette['M7'] = maquette['M7'].value + soldeN_1
                print(compte)
            case '109':
                maquette['L8'] = maquette['L8'].value + soldeN
                maquette['M8'] = maquette['M8'].value + soldeN_1
                print(compte)
            case '105':
                maquette['L9'] = maquette['L9'].value + soldeN
                maquette['M9'] = maquette['M9'].value + soldeN_1
                print(compte)
            case '106':
                maquette['L10'] = maquette['L10'].value + soldeN
                maquette['M10'] = maquette['M10'].value + soldeN_1
                print(compte)
            case '111'|'112'|'113':
                maquette['L11'] = maquette['L11'].value + soldeN
                maquette['M11'] = maquette['M11'].value + soldeN_1
                print(compte)
            case '118':
                maquette['L12'] = maquette['L12'].value + soldeN
                maquette['M12'] = maquette['M12'].value + soldeN_1
                print(compte)
            case '121'|'129':
                if compte[0:2]=='121':
                    maquette['L13'] = maquette['L13'].value + soldeN
                    maquette['M13'] = maquette['M13'].value + soldeN_1
                else:
                    maquette['L13'] = maquette['L13'].value - soldeN
                    maquette['M13'] = maquette['M13'].value - soldeN_1
                print(compte)
            case '131'|'139':
                maquette['L14'] = maquette['L14'].value + soldeN
                maquette['M14'] = maquette['M14'].value + soldeN_1
                print(compte)
            case '181'|'182'|'183'|'184':
                maquette['L18'] = maquette['L18'].value + soldeN
                maquette['M18'] = maquette['M18'].value + soldeN_1
                print(compte)
            case '185':
                if debitN-creditN < 0:
                    maquette['D28'] = maquette['D28'].value + soldeN
                if debitN_1-creditN_1 < 0:
                    maquette['G28'] = maquette['G28'].value + soldeN_1
                if debitN - creditN < 0:
                    maquette['L27'] = maquette['L27'].value + soldeN
                if debitN_1 - creditN_1 < 0:
                    maquette['M27'] = maquette['M27'].value + soldeN_1
                print(compte)
            case '211':
                maquette['D8'] = maquette['D8'].value + soldeN
                maquette['G8'] = maquette['G8'].value + soldeN_1
                print(compte)
            case '212'|'213'|'214':
                maquette['D9'] = maquette['D9'].value + soldeN
                maquette['G9'] = maquette['G9'].value + soldeN_1
                print(compte)
            case '215'|'216':
                maquette['D10'] = maquette['D10'].value + soldeN
                maquette['G10'] = maquette['G10'].value + soldeN_1
                print(compte)
            case '217'|'218':
                if compte[0:4]!= '2181':
                    maquette['D11'] = maquette['D11'].value + soldeN
                    maquette['G11'] = maquette['G11'].value + soldeN_1
                    print(compte)
            case  '231'|'232'|'233'|'237':
                maquette['D14'] = maquette['D14'].value + soldeN
                maquette['G14'] = maquette['G14'].value + soldeN_1
                print(compte)
            case '234'|'235'|'238':
                maquette['D15'] = maquette['D15'].value + soldeN
                maquette['G15'] = maquette['G15'].value + soldeN_1
                print(compte)
            case '245':
                maquette['D17'] = maquette['D17'].value + soldeN
                maquette['G17'] = maquette['G17'].value + soldeN_1
                print(compte)
            case '251'|'252':
                maquette['D18'] = maquette['D18'].value + soldeN
                maquette['G18'] = maquette['G18'].value + soldeN_1
                print(compte)
            case '282'|'292':
                maquette['E13'] = maquette['E13'].value + soldeN
                maquette['G13'] = maquette['G13'].value - soldeN_1
                print(compte)
            case '284'|'294':
                if compte[0:4]!='2845' and compte[0:4]!='2945' and compte[0:4]!='2949':
                    maquette['E16'] = maquette['E16'].value + soldeN
                    maquette['G16'] = maquette['G16'].value - soldeN_1
                    print(compte)
            case '296':
                maquette['E20'] = maquette['E20'].value + soldeN
                maquette['G20'] = maquette['G20'].value - soldeN_1
                print(compte)
            case '297':
                maquette['E21'] = maquette['E21'].value + soldeN
                maquette['G21'] = maquette['G21'].value - soldeN_1
                print(compte)
            case '409':
                maquette['D26'] = maquette['D26'].value + soldeN
                maquette['G26'] = maquette['G26'].value + soldeN_1
                print(compte)
            case '419':
                maquette['L24'] = maquette['L24'].value + soldeN
                maquette['M24'] = maquette['M24'].value + soldeN_1
                print(compte)
            case '478':
                maquette['D33'] = maquette['D33'].value + soldeN
                maquette['G33'] = maquette['G33'].value + soldeN_1
                print(compte)
            case '479':
                maquette['L34'] = maquette['L34'].value + soldeN
                maquette['M34'] = maquette['M34'].value + soldeN_1
                print(compte)
            case '481'|'482'|'484':
                maquette['L23'] = maquette['L23'].value + soldeN
                maquette['M23'] = maquette['M23'].value + soldeN_1
                print(compte)
            case '485'|'488':
                maquette['D23'] = maquette['D23'].value + soldeN
                maquette['G23'] = maquette['G23'].value + soldeN_1
                print(compte)
            case '490':
                maquette['E26'] = maquette['E26'].value + soldeN
                maquette['G26'] = maquette['G26'].value - soldeN_1
                print(compte)
            case '491':
                maquette['E27'] = maquette['E27'].value + soldeN
                maquette['G27'] = maquette['G27'].value - soldeN_1
                print(compte)
            case '492'|'493'|'494'|'495'|'496'|'497':
                maquette['E28'] = maquette['E28'].value + soldeN
                maquette['G28'] = maquette['G28'].value - soldeN_1
                print(compte)
            case '498':
                maquette['E23'] = maquette['E23'].value + soldeN
                maquette['G23'] = maquette['G23'].value - soldeN_1
                print(compte)
            case '499'|'599':
                if compte[0:4]!='4998':
                    maquette['L28'] = maquette['L28'].value + soldeN
                    maquette['M28'] = maquette['M28'].value + soldeN_1
                print(compte)
            case '564'|'565':
                maquette['L31'] = maquette['L31'].value + soldeN
                maquette['M31'] = maquette['M31'].value + soldeN_1
            case '561'|'566':
                maquette['L32'] = maquette['L32'].value + creditN
                maquette['M32'] = maquette['M32'].value + creditN_1
                print(compte)
            case '581'|'582':
                if debitN-creditN < 0:
                    maquette['D32'] = maquette['D32'].value + soldeN
                if debitN_1-creditN_1 < 0:
                    maquette['G32'] = maquette['G32'].value + soldeN_1
                print(compte)
            case '590':
                maquette['E30'] = maquette['E30'].value + soldeN
                maquette['G30'] = maquette['G30'].value - soldeN_1
                print(compte)
            case '591':
                maquette['E31'] = maquette['E31'].value + soldeN
                maquette['G31'] = maquette['G31'].value - soldeN_1
                print(compte)
            case '592'|'593'|'594':
                maquette['E32'] = maquette['E32'].value + soldeN
                maquette['G32'] = maquette['G32'].value - soldeN_1
                print(compte)

        match compte[0:4]:
            case '2181'|'2191':
                maquette['D8'] = maquette['D8'].value + soldeN
                maquette['G8'] = maquette['G8'].value + soldeN_1
            case '2193':
                maquette['D9'] = maquette['D9'].value + soldeN
                maquette['G9'] = maquette['G9'].value + soldeN_1
                print(compte)
            case '2198':
                maquette['D11'] = maquette['D11'].value + soldeN
                maquette['G11'] = maquette['G11'].value + soldeN_1
                print(compte)
            case '2391':
                maquette['D14'] = maquette['D14'].value + soldeN
                maquette['G14'] = maquette['G14'].value + soldeN_1
                print(compte)
            case '2392'|'2393':
                maquette['D15'] = maquette['D15'].value + soldeN
                maquette['G15'] = maquette['G15'].value + soldeN_1
                print(compte)
            case '2495':
                maquette['D17'] = maquette['D17'].value + soldeN
                maquette['G17'] = maquette['G17'].value + soldeN_1
                print(compte)
            case '2811'|'2818'|'2918'|'2919':
                maquette['E8'] = maquette['E8'].value + soldeN
                maquette['G8'] = maquette['G8'].value - soldeN_1
                print(compte)
            case '2812'|'2813'|'2814'|'2912'|'2913'|'2914'|'2919':
                maquette['E9'] = maquette['E9'].value + soldeN
                maquette['G9'] = maquette['G9'].value - soldeN_1
                print(compte)
            case '2815'|'2816'|'2915'|'2916':
                maquette['E10'] = maquette['E10'].value + soldeN
                maquette['G10'] = maquette['G10'].value - soldeN_1
                print(compte)
            case '2817'|'2818'|'2918'|'2919':
                maquette['E11'] = maquette['E11'].value + soldeN
                maquette['G11'] = maquette['G11'].value - soldeN_1
                print(compte)
            case '2831'|'2832'|'2833'|'2837'|'2931'|'2932'|'2933'|'2937'|'2939':
                maquette['E14'] = maquette['E14'].value + soldeN
                maquette['G14'] = maquette['G14'].value - soldeN_1
                print(compte)
            case '2834'|'2835'|'2838'|'2934'|'2935'|'2938'|'2939':
                maquette['E15'] = maquette['E15'].value + soldeN
                maquette['G15'] = maquette['G15'].value - soldeN_1
                print(compte)
            case '2845'|'2945'|'2949':
                if compte[0:4]=='2949':
                    maquette['E15'] = maquette['E15'].value + soldeN
                maquette['E17'] = maquette['E17'].value + soldeN
                maquette['G17'] = maquette['G17'].value - soldeN_1
                print(compte)
            case '2951'|'2952':
                maquette['E18'] = maquette['E18'].value + soldeN
                maquette['G18'] = maquette['G18'].value - soldeN_1
                print(compte)
            case '4998':
                maquette['L23'] = maquette['L23'].value + soldeN
                maquette['M23'] = maquette['M23'].value + soldeN_1

maquette['A2'] =  maquette['A2'].value + nom
maquette['A3'] = maquette['A3'].value + identifiant
maquette['C2'] = maquette['C2'].value + str(date)
maquette['C3'] = maquette['C3'].value + str(duree)



wb_resultat = xw.Book('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')
ws_resultat = wb_resultat.sheets[0]
wb_resultat.app.calculate()
valeur_g48 = ws_resultat.range("G48").value
valeur_h48 = ws_resultat.range("H48").value
print("Valeur de G48 :", valeur_g48)
wb_maquette = xw.Book("C:\laragon\www\projet_christian\maquette.xlsx")
ws_maquette = wb_maquette.sheets[0]
ws_maquette.range("L14").value = valeur_g48

wb_resultat.save()
wb_resultat.close()

wb_maquette.save()
wb_maquette.close()

start = debut(ws)
ws2 = openpyxl.load_workbook('C:/laragon/www/projet_christian/site web/fichiers/resultat'+str(client)+'.xlsx')
wb2 = ws2.active
print(wb2['G48'].value)
maquette['L14'].value = valeur_g48
maquette['M14'].value = valeur_h48
ajouter_des_0(ws,start)
etablir_le_bilan(ws,start)
mqt.save('C:/laragon/www/projet_christian/site web/fichiers/bilanfinal'+str(client)+'.xlsx')
os.startfile('C:/laragon/www/projet_christian/site web/fichiers/bilanfinal'+str(client)+'.xlsx')
os.system("taskkill /f /im excel.exe")
mqt.close()
wb.close()

