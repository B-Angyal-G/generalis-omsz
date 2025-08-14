import random
from openpyxl import load_workbook

def niceprint (A, D, SWITCH):
    # D: NAPOK SZÁMA
    # SWITCH 0: CSAK A DÁTUMHOZ TARTOZÓ ELEMEKET RAJZOLJA KI
    #       1: MINDEN ELEMET KIÍR PARAMÉTER SÁVVAL EGYÜTT
    P = len(A[0]) - D - 1  # PARAMÉTEREK SZÁMA
    if SWITCH == 0:
        # NAPOK KEZD
        print('{:<14}{:<1}'.format(' ', '1'), end='  ')
        if len(A[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(2, 10):
                print(i, end='  ')
            for i in range(10, D + 1):
                print(i, end=' ')
        else:
            for i in range(2, D + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(A)):
            print('{:<13}{:>1}'.format(A[i][0], '|'), end='')
            for j in range(len(A[i]) - D, len(A[i])):
                print(A[i][j], end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE
    # TELJES TÁBLÁZATOT KIRAJZOLJA
    elif SWITCH == 1:
        # NAPOK KEZD     LIST a: ÁTMENETI DÁTUM TÖMB
        a = list(range(1, len(A[0])))
        if len(a) > D:
            for i in range(0, P):
                a[i] = 0
            for i in range(P, len(a)):
                a[i] = a[i] - P

        print('{:<14}{:<1}'.format(' ', a[0]), end=' ')
        if len(a) > P + 8:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(1, P + 8):
                print(a[i], end=' ')
            for i in range(P + 8, len(a)):
                print(a[i], end=' ')
        else:
            for i in range(1, len(a)):
                print(a[i], end=' ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(A)):
            print('{:<13}{:>1}'.format(A[i][0], '|'), end='')
            for j in range(len(A[i]) - 1):
                print(A[i][j + 1], end=' ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE
    # KÉRÉSEK KIÍRATÁSA

    elif SWITCH == 2:
        # NAPOK KEZD
        print('{:<14}{:<1}'.format(' ', '1'), end='  ')
        if len(A[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(2, 10):
                print(i, end='  ')
            for i in range(10, D + 1):
                print(i, end=' ')
        else:
            for i in range(2, D + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(A)):
            print('{:<13}{:>1}'.format(A[i][0], '|'), end='')
            for j in range(len(A[i]) - D, len(A[i])):
                if A[i][j] == 0:
                    print('x', end='  ')
                elif A[i][j] == 6:
                    print('e', end='  ')
                else:
                    print(' ', end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE
def draw (d):
    q = 10000
    s = 0
    w = 0
    for i in range(len(d)):
        if d[i] == 6:   # HA MÁR BE VAN OSZTVA VALAKI
            return i
    for i in range(len(d)):
        w = int(w + d[i] * q)
    if w == 0:
        return -1
    x = random.randint(1, w)
    for i in range(len(d)):
        s = s + d[i] * q
        if x <= s:
            return i
def service_tm (nevek, d):
    # Szolgálati idő kiosztása
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    w = int(d / len(nevek))
    s = 0
    for j in range(len(nevek)):
        for i in time:
            if nevek[j][i] > 1:
                nevek[j][1] += 1
    for j in range(len(nevek)):
        if nevek[j][1] < w:
            nevek[j][1] = w
    if w * len(nevek) != d:
        nevek[1][1] = nevek[1][1] + 1  # Zolnai EL
        while s != (d - w * len(nevek)):
            r = random.randint(0, len(nevek) - 1)
            if nevek[r][1] == w:
                nevek[r][1] = nevek[r][1] + 1
                s = s + 1
        nevek[1][1] = nevek[1][1] - 1  # Zolnai VISSZA

def check (nevek, d):  # LEELLENŐRZI A BEOSZTÁST
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    p = len(nevek[0]) - d - 1
    v = 0
    for i in time:
        s = 0
        for j in range(len(nevek)):
            if nevek[j][i] == 6:
                s = s + 1
        if s == 0:
            print(i - p, 'napra nincs beosztva senki!')
            v = 1
        if s > 1:
            print(i - p, 'napra sokan vannak!')
            v = 1
    if v == 0:
        print('CHECK OK!')
def fix_wish (nevek,j,i,d, WEIGHT1, WEIGHT2):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    for k in range(len(nevek)):
        nevek[k][1] = int(nevek[k][1])
    if nevek[j][i] == None:
        nevek[j][i] = 1
    elif nevek[j][i] == 'x':
        nevek[j][i] = 0
        if i != time[0]:
            nevek[j][i-1] = 0
    elif nevek[j][i] == 'y':
        nevek[j][i] = 0
    elif nevek[j][i] == 'e':
        nevek[j][i] = 6             # KRITÉRIUMOK: NEM LEHET 0 VAGY 6 AMIT MÓDOSÍTANI AKARUNK.
        if i - 1 >= time[0]:
            nevek[j][i - 1] = 0
        if i - 2 >= time[0]:
            if nevek[j][i - 2] == 0:
                pass
            elif nevek[j][i - 2] == 6:
                pass
            elif nevek[j][i - 2] == 'e':
                pass
            elif nevek[j][i - 2] == 'x':
                pass
            elif nevek[j][i - 2] == 'y':
                pass
            else:
                nevek[j][i - 2] = WEIGHT1
        if i - 3 >= time[0]:
            if nevek[j][i - 3] == 0:
                pass
            elif nevek[j][i - 3] == 6:
                pass
            elif nevek[j][i - 3] == 'e':
                pass
            elif nevek[j][i - 3] == 'x':
                pass
            elif nevek[j][i - 3] == 'y':
                pass
            else:
                nevek[j][i - 3] = WEIGHT2
        if i + 1 <= time[d - 1]:
            nevek[j][i + 1] = 0
        if i + 2 <= time[d - 1]:
            if nevek[j][i + 2] == 0:
                pass
            elif nevek[j][i + 2] == 6:
                pass
            elif nevek[j][i + 2] == 'e':
                pass
            elif nevek[j][i + 2] == 'x':
                pass
            elif nevek[j][i + 2] == 'y':
                pass
            else:
                nevek[j][i + 2] = WEIGHT1
        if i + 3 <= time[d - 1]:
            if nevek[j][i + 3] == 0:
                pass
            elif nevek[j][i + 3] == 6:
                pass
            elif nevek[j][i + 3] == 'e':
                pass
            elif nevek[j][i + 3] == 'x':
                pass
            elif nevek[j][i + 3] == 'y':
                pass
            else:
                nevek[j][i + 3] = WEIGHT2
    elif nevek[j][i] == 6:     # UGYANAZ, MINT 'e'-re
        nevek[j][i] = 6
        if i - 1 >= time[0]:
            nevek[j][i - 1] = 0
        if i - 2 >= time[0]:
            if nevek[j][i - 2] == 0:
                pass
            elif nevek[j][i - 2] == 6:
                pass
            elif nevek[j][i - 2] == 'e':
                pass
            elif nevek[j][i - 2] == 'x':
                pass
            elif nevek[j][i - 2] == 'y':
                pass
            else:
                nevek[j][i - 2] = WEIGHT1
        if i - 3 >= time[0]:
            if nevek[j][i - 3] == 0:
                pass
            elif nevek[j][i - 3] == 6:
                pass
            elif nevek[j][i - 3] == 'e':
                pass
            elif nevek[j][i - 3] == 'x':
                pass
            elif nevek[j][i - 3] == 'y':
                pass
            else:
                nevek[j][i - 3] = WEIGHT2
        if i + 1 <= time[d - 1]:
            nevek[j][i + 1] = 0
        if i + 2 <= time[d - 1]:
            if nevek[j][i + 2] == 0:
                pass
            elif nevek[j][i + 2] == 6:
                pass
            elif nevek[j][i + 2] == 'e':
                pass
            elif nevek[j][i + 2] == 'x':
                pass
            elif nevek[j][i + 2] == 'y':
                pass
            else:
                nevek[j][i + 2] = WEIGHT1
        if i + 3 <= time[d - 1]:
            if nevek[j][i + 3] == 0:
                pass
            elif nevek[j][i + 3] == 6:
                pass
            elif nevek[j][i + 3] == 'e':
                pass
            elif nevek[j][i + 3] == 'x':
                pass
            elif nevek[j][i + 3] == 'y':
                pass
            else:
                nevek[j][i + 3] = WEIGHT2
def check_prog (nevek, d):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    p = len(nevek[0]) - d - 1
    v = 0
    for i in time:
        s = 0
        for j in range(len(nevek)):
            if nevek[j][i] == 6:
                s = s + 1
        if s == 0:
            v = 1
            return 0
        if s > 1:
            v = 1
            return 0
    if v == 0:
        return 1
# HA JÓ RETURN 1, HA NEM RETURN 0
def basic_check_possibility (nevek,d):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    FLAG = 1       #
    for i in time:
        zero = 0
        six = 0
        for j in range(len(nevek)):     # MINDEN NAPON VÉGIGPÁSZTÁZZA A KÉRÉSEKET
            if nevek[j][i] == 0:
                zero += 1
            elif nevek[j][i] == 6:
                six += 1
        if zero == len(nevek):
            print(i,'napra nem lehet beosztani senkit.')
            FLAG = 0
        if six > 1:
            print(i,'napra ketten is be lettek írva.')
            FLAG = 0
    if FLAG == 0:
        return 0
    else:
        return 1

def compare(nevek, wish, d): #
    time = list(range(len(wish[0]) - d, len(wish[0])))
    p = len(wish[0]) - d - 1
    OK = 1                      # JÓ-E AZ ÖSSZEHASONLÍTÁS
    for j in range(len(wish)):
        for i in time:
            if wish[j][i] == 0:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem kapta meg a szabadnapot', i-p, 'napon.')
                    OK = 0
            if wish[j][i] == 6:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem lett beosztva', i-p, 'napon.')
                    OK = 0
    if OK == 1:
        print('Kérelmek rendben.')
def main():
    # MUNKATÖMBÖK LÉTREHOZÁSA KEZD
    print('Szeretné importálni a kéréseket?')
    # i/n BEKÉRÉSE
    s = str(input('i/n: '))
    a = 0
    if s == 'i':
        a = 1
    if s == 'n':
        a = 1
    while a != 1:
        s = str(input('i/n: '))
        if s == 'i':
            a = 1
        if s == 'n':
            a = 1
    # BEKÉRÉS VÉGE
    if s == 'n':
        d = 31  # NAPOK SZÁMA ALAPÉRTELMEZETT
        WEIGHT1 = 0.1
        WEIGHT2 = 0.3
        u = 0
        while u == 0:
            try:
                d = int(input('Hány napos a hónap?\n'))
                if d > 35:
                    print('Egész számot kérek 28-35-ig!')
                elif d < 8:
                    print('Egész számot kérek 28-35-ig!')
                else:
                    u = 1
            except ValueError:
                print('Egész számot kérek 35 alatt!')

        legend = ['Name       ', 0]  # FEJLÉC
        legend.extend(list(range(1, d + 1)))
        nevek = (['Farkas T.',   0],
                 ['Zolnai Sz.',  0],
                 ['Kelemen R.',  0],
                 ['Szőllősi E.', 0],
                 ['Kriskó I.',   0])
        p = len(nevek[0]) - 1  # PARAMÉTEREK SZÁMA
        h = 0
        for i in range(len(nevek)):
            nevek[i].extend(list(range(d)))
            for j in range(d):
                nevek[i][p + j + 1] = 1
        # MUNKATÖMB LÉTREHOZÁSA VÉGE

        # print( 'Első nap indexe', len(nevek[0])-d )
        # print( 'Utolsó nap indexe', len(nevek[0])-1 )
        time = list(range(len(nevek[0]) - d, len(nevek[0])))

        #niceprint(nevek,d,0)

        # KÉRÉSEK MEGADÁSA
        print('Kérések megadása egyesével. \
Simán a nap megadása azt eredményezi, hogy szabadnapot kér lelépés nélkül.\n \
1xx megadási mód: szabadnap kérelem, lelépéssel is jó. \n 6xx megadási mód: fix nap kérése. \n \
Ahol xx helyére a hónap megfelelő napja írandó.')
        print('Napok megadása után "q" beadásával lehet továbblépni.')
        s = ''
        for j in range(len(nevek)):
            while s != 'q':
                print(nevek[j][0], end=' ')
                s = input('kérés: ')
                try:
                    s = int(s)
                    OK = 0          # JÓ INPUTOT ADTAK-E MEG?
                    k = s // 100
                    if k == 0:      # SIMA NAPMEGADÁS = KÉRÉS LELÉPÉS NÉLKÜL
                        OK = 1
                    elif k == 1:    # KÉRÉS LELÉPÉSSEL
                        OK = 1
                    elif k == 6:    # FIX NAP
                        OK = 1
                    else:
                        print ('Nem jó az előtag.')
                    s = s % 100
                    if OK == 1:
                        if s <= d:
                            if s > 0:
                                if k == 0:
                                    nevek[j][s+p] = 0
                                    if s+p != time[0]:
                                        nevek[j][s+p-1] = 0
                                if k == 1:
                                    nevek[j][s+p] = 0
                                if k == 6:
                                    nevek[j][s+p] = 6           # KRITÉRIUMOK: NEM LEHET 0 VAGY 6 AMIT MÓDOSÍTANI AKARUNK.
                                    if s+p-1 >= time[0]:
                                        nevek[j][s+p-1] = 0
                                    if s+p-2 >= time[0]:
                                        if nevek[j][s+p-2] == 0:
                                            pass
                                        elif nevek[j][s+p-2] == 6:
                                            pass
                                        else:
                                            nevek[j][s+p-2] = WEIGHT1
                                    if s+p-3 >= time[0]:
                                        if nevek[j][s+p-3] == 0:
                                            pass
                                        elif nevek[j][s+p-3] == 6:
                                            pass
                                        else:
                                            nevek[j][s+p-3] = WEIGHT2
                                    if s+p+1 <= time[d-1]:
                                        nevek[j][s+p+1] = 0
                                    if s+p+2 <= time[d-1]:
                                        if nevek[j][s+p+2] == 0:
                                            pass
                                        elif nevek[j][s+p+2] == 6:
                                            pass
                                        else:
                                            nevek[j][s+p+2] = WEIGHT1
                                    if s+p+3 <= time[d-1]:
                                        if nevek[j][s+p+3] == 0:
                                            pass
                                        elif nevek[j][s+p+3] == 6:
                                            pass
                                        else:
                                            nevek[j][s+p+3] = WEIGHT2
                            else:
                                print('Nincs olyan nap!')
                        else:
                            print('Nincs olyan nap!')
                except ValueError:
                    if s != 'q':
                        print('Egész számot kérek vagy "q" továbblépéshez!')
            s = ''
        # KÉRÉSEK MEGADÁSA VÉGE
    if s == 'i':
        workbook = load_workbook(filename="./keresek_tiszt.xlsx")
        # ELSŐ SHEET
        worksheet = workbook.worksheets[0]
        # 2D-S LISTÁVÁ KONVERTÁLÁS
        row_list = []
        for r in worksheet.rows:
            column = [cell.value for cell in r]
            row_list.append(column)

        d = row_list[0][1]
        WEIGHT1 = float(row_list[1][1])
        WEIGHT2 = float(row_list[2][1])
        nevek = list(range(len(row_list) - 4))
        for i in range(len(nevek)):
            nevek[i] = list(range(d + 2))
        for i in range(len(nevek)):
            for j in range(len(nevek[i])):
                nevek[i][j] = row_list[i + 4][j]
        # for i in range(len(nevek)):
        #     print(nevek[i])
        # KÉRÉSEK RÖGZÍTÉSE
        time = list(range(len(nevek[0]) - d, len(nevek[0])))
        for j in range(len(nevek)):
            for i in time:
                fix_wish(nevek, j, i, d, WEIGHT1, WEIGHT2)
        if basic_check_possibility(nevek,d) == 0:
            return 0

    print('\nEzek a kérések:')
    niceprint(nevek,d,2)

    # SZOLGÁLATI NAPOK MÓDOSÍTÁSA
    service_tm(nevek,d)
    s = ''
    k = ''
    service = 0
    print('\nSzeretné változtatni a kiosztandó szolgálati napok számát \
(összes kiosztandó nap, fixen megadottakkal együtt)?')
    for j in range(len(nevek)):
        print('{:<11}{:>1}'.format(nevek[j][0], ':'), end=' ')
        print(nevek[j][1])
    for j in range(len(nevek)):
        service = service + nevek[j][1]
    print('Összes műszak:', service)

    s = str(input('i/n: '))
    a = 0
    if s == 'i':
        a = 1
    if s == 'n':
        a = 1
    while a != 1:
        s = str(input('i/n: '))
        if s == 'i':
            a = 1
        if s == 'n':
            a = 1

    if service != d:
        service = 0
        s = 'i'
        print('\n\nValami nem jó a szolgálati napok számával.')
        for j in range(len(nevek)):
            print('{:<11}{:>1}'.format(nevek[j][0], ':'), end=' ')
            print(nevek[j][1])
            print('')
    while s == 'i':
        print('Sorban módosítsa a szolgálati napok számát úgy, hogy az összegük kiadja a hónap napjainak számát.\n\
A "q" beadásával léphet tovább.')
        for j in range(len(nevek)):
            while k != 'q':
                print('{:<11}{:>1}'.format(nevek[j][0], ':'), end=' ')
                print(nevek[j][1], end='\t\t')
                k = input('Változtatás: ')
                try:
                    k = int(k)
                    nevek[j][1] = k
                    k = 'q'
                except ValueError:
                    if k != 'q':
                        print('Egész számot kérek vagy "q" továbblépéshez!')
            k = ''
        service = 0
        for j in range(len(nevek)):
            service = service + nevek[j][1]
        if service != d:
            print('\nValami nem jó a szolgálati napok számával.')
            if d > service:
                print('Összes műszak:', service, '\t\tHiányzik:', d - service, 'műszak.')
            else:
                print('Összes műszak:', service, '\t\tTöbb van:', service - d, 'műszakkal.')
            for j in range(len(nevek)):
                print('{:<11}{:>1}'.format(nevek[j][0], ':'), end=' ')
                print(nevek[j][1])
            print('')
        else:
            s = 'n'
    # SZOLGÁLATI NAPOK MÓDOSÍTÁSA VÉGE

    # SZOLGÁLATI NAPOK MÓDOSÍTÁSA: FIX NAPOKKAL CSÖKKENTÉS
    for j in range(len(nevek)):
        for i in time:
            if nevek[j][i] > 1:
                nevek[j][1] -= 1
    # ELLENŐRZÉS, HOGY NEM OSZTOTTÁK-E KI VALAKINEK AZ ÖSSZES MŰSZAKJÁT
    for j in range(len(nevek)):
        if nevek[j][1] == 0:
            for i in time:
                if nevek[j][i] <= 1:
                    nevek[j][i] = 0

    # KÍVÁNSÁGOK RÖGZÍTÉSE
    wish = list(range(len(nevek)))
    for i in range(len(nevek)):
        wish[i] = list(range(len(nevek[i])))
    for i in range(len(nevek)):  # TÁBLÁZAT MÁSOLÁS
        for j in range(len(nevek[i])):
            wish[i][j] = nevek[i][j]

    #niceprint(nevek,d,0)

    # GENERÁLÁSHOZ VÁLTOZÓK
    h = 0                                   # AMÍG NEM 1 ADDIG NEM JÓ A GENERÁLÁS
    nevek_tmp = list(range(len(nevek)))     # ÁTMENETI TÁBLÁZAT
    for i in range(len(nevek_tmp)):
        nevek_tmp[i] = list(range(len(nevek[0])))
    tmp = list(range(len(nevek)))           # ÁTMENETI TÖMB SORSOLÁSHOZ 1 NAPHOZ
    g = 0                                   # GENERÁLÁSOK SZÁMLÁLÓJA
    GEN_MAX = 5000                          # GENERÁLÁSOK MAXIMUMA

    while h == 0:
        g = g + 1
        if g > GEN_MAX:
            print('Túl sok a generálás! Lehet, hogy a ')
            break
        e = 1                           # SORSOLÁS PARAMÉTERE
        for i in range(len(nevek)):     # ÁTMENETI TÁBLÁZAT MÁSOLÁSA: INICIALIZÁLÁS
            for j in range(len(nevek[0])):
                nevek_tmp[i][j] = nevek[i][j]
        for i in time:
            for j in range(len(tmp)):
                if nevek[j][i] == 6:        # HA MÁR VALAKI BE VAN OSZTVA AZ ADOTT KOCSIRA,
                    tmp[j] = 6              # AUTÓMATIKUSAN Ő FOGJA KAPNI A MŰSZAKOT
                    nevek_tmp[j][1] += 1    # EZUTÁN CSÖKKENTVE LESZ
                else:
                    tmp[j] = nevek_tmp[j][i]
            e = draw(tmp)
            if e == -1:
                break
            nevek_tmp[e][i] = 6                     # 6 == ESETKOCSI SZÁMA
            nevek_tmp[e][1] = nevek_tmp[e][1] - 1   # SZOLGÁLATI NAPOK SZÁMÁNAK CSÖKKENTÉSE
            if i + 1 < len(nevek_tmp[0]):
                nevek_tmp[e][i + 1] = 0
            if i + 2 < len(nevek_tmp[0]):
                if nevek_tmp[e][i + 2] == 0:
                    pass
                elif nevek_tmp[e][i + 2] == 6:
                    pass
                else:
                    nevek_tmp[e][i + 2] = WEIGHT1
            if i + 3 < len(nevek_tmp[0]):
                if nevek_tmp[e][i + 3] == 0:
                    pass
                elif nevek_tmp[e][i + 3] == 6:
                    pass
                else:
                    nevek_tmp[e][i + 3] = WEIGHT2
            # Többiek nullázása
            for k in range(len(nevek_tmp)):
                if k != e:
                    nevek_tmp[k][i] = 0
            # Ellenőrzés, hogy elég napot kapott-e
            if nevek_tmp[e][1] == 0:
                for k in range(i + 1, len(nevek_tmp[0])):
                    nevek_tmp[e][k] = 0
        if e == -1:
            continue
        h = check_prog(nevek_tmp, d)
        if h == 1:
            for i in range(len(nevek)):  # TÁBLÁZAT MÁSOLÁS
                for j in range(len(nevek[0])):
                    nevek[i][j] = nevek_tmp[i][j]
            # SZOLGALATI NAPOK OSSZESZAMOLASA
            for i in range(len(nevek)):
                nevek[i][1] = 0
            for j in range(len(nevek)):
                for i in time:
                    if nevek[j][i] == 6:
                        nevek[j][1] = nevek[j][1] + 1
            print('')
            niceprint(nevek, d, 0)
            print('Szeretne újat generálni? i/n')
            s = ''
            s = str(input(''))
            while s != 'n':
                if s == 'i':
                    h = 0
                    s = 'n'
                    for i in range(len(nevek)):  # TÁBLÁZAT MÁSOLÁS
                        for j in range(len(nevek[i])):
                            nevek[i][j] = wish[i][j]
                else:
                    print('i/n:', end=' ')
                    s = str(input(''))
    input('Salut.')

main()