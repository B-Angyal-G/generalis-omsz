import random
import copy as c
import sys
from openpyxl import load_workbook
import xlsxwriter

def niceprint(nevek, d, SWITCH, IFNAPPALOS):
    # SWITCH 0: CSAK A DÁTUMHOZ TARTOZÓ ELEMEKET RAJZOLJA KI
    #        1: MINDEN ELEMET KIÍR PARAMÉTER SÁVVAL EGYÜTT
    #        2: KÉRÉSEK KIÍRATÁSÁHOZ VAN: SZABADNAPOK X-SZEL JELÖLVE
    #        3: VÉGEREDMÉNY KIÍRATÁSA: ÜRES HELYEK '_' FELTÖLTVE
    #        4: OMSZ-OS BEOSZTÁS SZERŰ KIRAJZOLTATÁS (MINDENT EGYBE)
    # IFNAPPALOS 0: CSAK A 24-ES MŰSZAKOKAT RAJZOLJA KI
    #            1: CSAK A NAPPALOS MŰSZAKOTAT RAJZOLJA KI
    #            2: MINDKETTŐT KIRAJZOLJA
    P = len(nevek[0]) - d - 1  # PARAMÉTEREK SZÁMA
    if SWITCH == 0:
        # NAPOK KEZD
        print('{:<15}{:<1}'.format(' ', '1'), end='  ')
        if len(nevek[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(2, 10):
                print(i, end='  ')
            for i in range(10, d + 1):
                print(i, end=' ')
        else:
            for i in range(2, d + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(nevek)):
            print('{:<14}{:>1}'.format(nevek[i][0], '|'), end='')
            for j in range(len(nevek[i]) - d, len(nevek[i])):
                print(nevek[i][j], end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE

    elif SWITCH == 1:
        # NAPOK KEZD     LIST nevek_tmp: ÁTMENETI DÁTUM TÖMB
        nevek_tmp = list(range(1, len(nevek[0])))
        if len(nevek_tmp) > d:
            for i in range(0, P):
                nevek_tmp[i] = 0
            for i in range(P, len(nevek_tmp)):
                nevek_tmp[i] = nevek_tmp[i] - P

        print('{:<15}{:<1}'.format(' ', nevek_tmp[0]), end='  ')
        if len(nevek_tmp) > P + 8:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(1, P + 8):
                print(nevek_tmp[i], end='  ')
            for i in range(P + 8, len(nevek_tmp)):
                print(nevek_tmp[i], end=' ')
        else:
            for i in range(1, len(nevek_tmp)):
                print(nevek_tmp[i], end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(nevek)):
            print('{:<14}{:>1}'.format(nevek[i][0], '|'), end=' ')

            for j in range(len(nevek[i]) - 1):
                print(nevek[i][j + 1], end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE
        # KÉRÉSEK KIÍRATÁSA

    elif SWITCH == 2:
        # NAPOK KEZD
        print('{:<15}{:<1}'.format(' ', 'm'), end='  ')
        if len(nevek[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(1, 10):
                print(i, end='  ')
            for i in range(10, d + 1):
                print(i, end=' ')
        else:
            for i in range(2, d + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(nevek)):
            print('{:<14}{:>1}'.format(nevek[i][0], '|'), end='')
            if IFNAPPALOS == 0:
                print(nevek[i][1], end='  ')
            elif IFNAPPALOS == 1:
                print(nevek[i][2], end='  ')
            for j in range(len(nevek[i]) - d, len(nevek[i])):
                if nevek[i][j] == 0:
                    print('x', end='  ')
                elif nevek[i][j] == 6:
                    print('e', end='  ')

                elif nevek[i][j] == 7:
                    print('7', end='  ')
                elif nevek[i][j] == 8:
                    print('8', end='  ')
                elif nevek[i][j] == 9:
                    print('n', end='  ')
                else:
                    print(' ', end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE

    elif SWITCH == 3:
        # NAPOK KEZD
        if IFNAPPALOS == 0:
            print('{:<15}{:<1}'.format(' ', 'm'), end='  ')
        elif IFNAPPALOS == 1:
            print('{:<15}{:<1}'.format(' ', 'n'), end='  ')
        elif IFNAPPALOS == 2:
            print('{:<15}{:<3}{:<1}'.format(' ', 'm', 'n'), end='  ')
        if len(nevek[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(1, 10):
                print(i, end='  ')
            for i in range(10, d + 1):
                print(i, end=' ')
        else:
            for i in range(2, d + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(nevek)):
            print('{:<14}{:>1}'.format(nevek[i][0], '|'), end='')
            if IFNAPPALOS == 0:
                print(nevek[i][1], end='  ')
            elif IFNAPPALOS == 1:
                print(nevek[i][2], end='  ')
            elif IFNAPPALOS == 2:
                print(nevek[i][1], end='  ')
                print(nevek[i][2], end='  ')
            for j in range(len(nevek[i]) - d, len(nevek[i])):
                if nevek[i][j] == 0:
                    print('_', end='  ')
                elif nevek[i][j] == 6:
                    print('e', end='  ')

                elif nevek[i][j] == 7:
                    print('7', end='  ')
                elif nevek[i][j] == 8:
                    print('8', end='  ')
                elif nevek[i][j] == 9:
                    print('n', end='  ')
                else:
                    print(' ', end='  ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE

    elif SWITCH == 4:
        # NAPOK KEZD
        print('{:<15}'.format(' '), end='')
        if len(nevek[0]) > 9:  # 9 FELETT 2 JEGYŰ SZÁMOK MIATT MÁSKÉPP KELL KIÍRNI
            for i in range(1, 10):
                print(i, end='  ')
            for i in range(10, d + 1):
                print(i, end=' ')
        else:
            for i in range(2, d + 1):
                print(i, end='  ')
        print('')
        # NAPOK VÉGE
        # TÁBLÁZAT KIÍRATÁSA KEZD
        for i in range(len(nevek)):
            print('{:<14}{:>1}'.format(nevek[i][0], '|'), end='')
            for j in range(len(nevek[i]) - d, len(nevek[i])):
                if nevek[i][j] == 0:
                    print(' ', end='  ')
                elif nevek[i][j] == 6:
                    print('7', end='  ')
                elif nevek[i][j] == 7:
                    print('7', end='  ')
                elif nevek[i][j] == 8:
                    print('8', end='  ')
                elif nevek[i][j] == 9:
                    print('7n', end=' ')
                else:
                    print(' ', end='  ')
            print('')
            print('{:<14}{:>1}'.format(' ', '|'), end='')
            for j in range(len(nevek[i]) - d, len(nevek[i])):
                if nevek[i][j] == 0:
                    if j > len(nevek[i]) - d:
                        if nevek[i][j-1] == 6:
                            print('7', end='  ')
                        elif nevek[i][j-1] == 7:
                            print('7', end='  ')
                        elif nevek[i][j-1] == 8:
                            print('8', end='  ')
                        else:
                            print(' ', end='  ')
                    else:
                        print(' ', end='  ')
                elif nevek[i][j] == 6:
                    print('e', end='  ')
                elif nevek[i][j] == 7:
                    print('p', end='  ')
                elif nevek[i][j] == 8:
                    print(' ', end='  ')
                elif nevek[i][j] == 9:
                    print('19', end=' ')
            print('')
        # TÁBLÁZAT KIÍRATÁSA VÉGE

def draw(tmp, k):
    q = 10000
    s = 0
    w = 0
    d = list()
    d = c.deepcopy(tmp)
    for i in range(len(d)):
        if d[i] == k:
            return i
        if d[i] == 6:  # HA MÁR ESETRE BE VAN OSZTVA VALAKI
            d[i] = 0
        if d[i] == 7:  # HA MÁR 7-ESRE BE VAN OSZTVA VALAKI
            d[i] = 0
        if d[i] == 8:  # HA MÁR 8-ASRA BE VAN OSZTVA VALAKI
            d[i] = 0
        if d[i] == 9:  # HA MÁR NAPPALOSRA BE VAN OSZTVA VALAKI
            d[i] = 0
    for i in range(len(d)):
        w = int(w + d[i] * q)
    if w == 0:
        return -1
    x = random.randint(1, w)
    for i in range(len(d)):
        s = s + d[i] * q
        if x <= s:
            return i

def service_tm(nevek, day):  # SZOLGÁLATI IDŐ KIOSZTÁSA
    # SZOLGÁLATI IDŐ KIOSZTÁSA 24-ES KOCSIKNAK
    # VAN EGY ELLENŐRZŐ RÉSZ, EZÉRT VAN VISSZATÉRÉSI ÉRTÉK
    # VISSZATÉRÉSI ÉRTÉK 0 == HIBA
    #                    1 == JÓ
    d = day * 3  # ÖSSZ MŰSZAK 3 KOCSI
    original = list(range(len(nevek)))
    time = list(range(len(nevek[0]) - day, len(nevek[0])))
    for j in range(len(nevek)):
        original[j] = nevek[j][1]
        nevek[j][1] = int(nevek[j][1])
    fix = 0         # FIX MŰSZAKOK ÖSSZEGE
    counter = 0     # HÁNYAN KAPTAK FIX MŰSZAKOT
    for j in range(len(nevek)):  # FIX MŰSZAKOK SZÁMA
        if nevek[j][1] > 0:
            fix += nevek[j][1]
            counter += 1
        if nevek[j][1] == -1:
            counter += 1
    for j in range(len(nevek)):  # FIXEN MEGADOTT MŰSZAKOK BEÍRÁSA
        if nevek[j][1] == 0:
            for i in time:
                if nevek[j][i] > 1:
                    nevek[j][1] += 1

    # ELLENŐRZÉS: FIXEN MEGADOTT MŰSZAKSZÁMOK ÉS EGYÉBKÉNT MEGADOTT FIX MŰSZAKOK
    #             NEM HALADJÁK-E MEG AZ ÖSSZES KIOSZTANDÓ MŰSZAK SZÁMÁT
    s = 0  # SZÁMLÁLÓ
    for j in range(len(nevek)):
        if nevek[j][1] > 0:
            s += nevek[j][1]
    if s > d:
        print('Több fix műszakszám és fixen megadott műszakok vannak a 24-es kocsikhoz, \
mint ahány műszak valójában kiosztandó.')
        return 0

    # MÁR CSAK (d - fix) MŰSZAKOT KELL KIOSZTANI
    if counter != len(nevek):
        average = int((d - fix) / (len(nevek) - counter))
    else:
        for j in range(len(nevek)):  # -1 -ES JELENTÉSE: AKIKNEK NEM KELL OSZTANI MŰSZAKOT
            if nevek[j][1] == -1:
                nevek[j][1] = 0
                for i in time:
                    nevek[j][i] = 0
        return 1
    for j in range(len(nevek)):
        if original[j] == 0:
            if nevek[j][1] < average:
                nevek[j][1] = average
    shift = 0
    for j in range(len(nevek)):     # EDDIG BEÍRT MŰSZAKOK ÖSSZESZÁMOLÁSA
        if nevek[j][1] > 0:         # -1 MIATT
            shift += nevek[j][1]
    while shift < d:
        r = random.randint(0, len(nevek) - 1)
        if original[r] == 0:
            if nevek[r][1] == average:
                nevek[r][1] = nevek[r][1] + 1
                shift += 1
    for j in range(len(nevek)):     # -1 -ES JELENTÉSE: AKIKNEK NEM KELL OSZTANI MŰSZAKOT
        if nevek[j][1] == -1:
            nevek[j][1] = 0
            for i in time:
                nevek[j][i] = 0
    return 1

def service_tm_nappalos(nevek, day, not_nappalos):
    # SZOLGÁLATI IDŐ KIOSZTÁSA NAPPALOSNAK
    # VAN EGY ELLENŐRZŐ RÉSZ, EZÉRT VAN VISSZATÉRÉSI ÉRTÉK
    # VISSZATÉRÉSI ÉRTÉK 0 == HIBA
    #                    1 == JÓ
    d = day - len(not_nappalos)  # ÖSSZ MŰSZAK
    original = list(range(len(nevek)))
    time = list(range(len(nevek[0]) - day, len(nevek[0])))
    for j in range(len(nevek)):
        original[j] = nevek[j][2]
        nevek[j][2] = int(nevek[j][2])
    fix = 0         # FIXEN MEGADOTT MŰSZAKSZÁMOK
    counter = 0     # HÁNYAN KAPTAK FIX MŰSZAKOT
    for j in range(len(nevek)):  # FIX MŰSZAKOK SZÁMA
        if nevek[j][2] > 0:
            fix += nevek[j][2]
            counter += 1
        if nevek[j][2] == -1:
            counter += 1
    for j in range(len(nevek)):  # FIXEN MEGADOTT MŰSZAKOK BEÍRÁSA
        if nevek[j][2] == 0:
            for i in time:
                if nevek[j][i] > 1:
                    nevek[j][2] += 1

    # ELLENŐRZÉS: FIXEN MEGADOTT MŰSZAKSZÁMOK ÉS EGYÉBKÉNT MEGADOTT FIX MŰSZAKOK
    #             NEM HALADJÁK-E MEG AZ ÖSSZES KIOSZTANDÓ MŰSZAK SZÁMÁT
    s = 0   # SZÁMLÁLÓ
    for j in range(len(nevek)):
        if nevek[j][2] > 0:
            s += nevek[j][2]
    if s > d:
        print('Több fix műszakszám és fixen megadott műszakok vannak a nappalos kocsihoz, \
mint ahány műszak valójában kiosztandó.')
        return 0

    # MÁR CSAK (d - fix) MŰSZAKOT KELL KIOSZTANI
    if counter != len(nevek):
        average = int((d - fix) / (len(nevek) - counter))
    else:
        for j in range(len(nevek)):  # -1 -ES JELENTÉSE: AKIKNEK NEM KELL OSZTANI MŰSZAKOT
            if nevek[j][2] == -1:
                nevek[j][2] = 0
                for i in time:
                    nevek[j][i] = 0
        return 1
    for j in range(len(nevek)):
        if original[j] == 0:
            if nevek[j][2] < average:
                nevek[j][2] = average
    shift = 0
    for j in range(len(nevek)):     # EDDIG BEÍRT MŰSZAKOK ÖSSZESZÁMOLÁSA
        if nevek[j][2] > 0:         # -1 MIATT
            shift += nevek[j][2]
    while shift < d:
        r = random.randint(0, len(nevek) - 1)
        if original[r] == 0:
            if nevek[r][2] == average:
                nevek[r][2] += 1
                shift += 1
    for j in range(len(nevek)):     # -1 -ES JELENTÉSE: AKIKNEK NEM KELL OSZTANI MŰSZAKOT
        if nevek[j][2] == -1:
            nevek[j][2] = 0
            for i in time:
                nevek[j][i] = 0
    return 1

def check(nevek, d, not_nappalos, IFNAPPALOS):  # LEELLENŐRZI A BEOSZTÁST
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    p = len(nevek[0]) - d - 1
    v = 1
    for k in range(6, 10):
        for i in time:
            s = 0
            for j in range(len(nevek)):
                if nevek[j][i] == k:
                    s = s + 1
            if s == 0:
                v = 0
                if k == 6:
                    print(i - p, 'napra nincs beosztva senki esetre!')
                if k == 7:
                    print(i - p, 'napra nincs beosztva senki nappalos 7-re!')
                if k == 8:
                    print(i - p, 'napra nincs beosztva senki nappalos 8-ra!')
                if IFNAPPALOS == 1:
                    if i in not_nappalos:
                        v = 1
                    else:
                        if k == 9:
                            print(i - p, 'napra nincs beosztva senki nappalosra!')
                else:
                    if k == 9:
                        v = 1
            if s > 1:
                v = 0
                if k == 6:
                    print(i - p, 'napra sokan vannak eseten!')
                if k == 7:
                    print(i - p, 'napra sokan vannak nappalos 7-en!')
                if k == 8:
                    print(i - p, 'napra sokan vannak nappalos 8-on!')
                if IFNAPPALOS == 1:
                    if k == 9:
                        print(i - p, 'napra sokan vannak nappalosra!')
            if IFNAPPALOS == 1:
                if k == 9:
                    if i in not_nappalos:
                        if s >= 1:
                            v = 0
                            print(i - p, 'napra valaki be van osztva nappalosra!')

    if v == 1:
        print('CHECK OK!')

def fix_wish(nevek, j, i, d, WEIGHT1, WEIGHT2):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    fix_all_set = {0, 6, 7, 8, 9, 'x', 'y', 'e', 'n'}
    fix_nappalos_set = {9, 'n'}
    fix_car_set = {6, 7, 8, 'e'}
    fix_free_set = {0, 'x', 'y'}
    for k in range(len(nevek)):
        for l in range(1, time[0]):
            nevek[k][l] = float(nevek[k][l])
    if nevek[j][i] == 'x':
        nevek[j][i] = 0
        if i != time[0]:
            nevek[j][i - 1] = 0
    elif nevek[j][i] == 'y':
        nevek[j][i] = 0
    elif nevek[j][i] in fix_nappalos_set:        # NAPPALOS -> CSAK SIMÁN KIHÚZZUK
        nevek[j][i] = 0
        if i != time[0]:
            nevek[j][i - 1] = 0
        elif i - 2 >= time[0]:
            if nevek[j][i - 2] in fix_all_set:
                pass
            else:
                nevek[j][i - 2] = WEIGHT1
        elif i - 3 >= time[0]:
            if nevek[j][i - 3] in fix_all_set:
                pass
            else:
                if nevek[j][i - 3] != WEIGHT1:
                    nevek[j][i - 3] = WEIGHT2
        elif i + 1 <= time[d - 1]:
            if nevek[j][i + 1] in fix_all_set:
                pass
            else:
                nevek[j][i + 1] = WEIGHT1
        elif i + 2 <= time[d - 1]:
            if nevek[j][i + 2] in fix_all_set:
                pass
            else:
                if nevek[j][i + 2] != WEIGHT1:
                    nevek[j][i + 2] = WEIGHT2
    elif nevek[j][i] in fix_car_set:
        if nevek[j][i] == 'e':
            nevek[j][i] = 6
        if i - 1 >= time[0]:
            nevek[j][i - 1] = 0
        if i - 2 >= time[0]:
            if nevek[j][i - 2] in fix_all_set:
                pass
            else:
                nevek[j][i - 2] = WEIGHT1
        if i - 3 >= time[0]:
            if nevek[j][i - 3] in fix_all_set:
                pass
            else:
                if nevek[j][i - 3] != WEIGHT1:
                    nevek[j][i - 3] = WEIGHT2
        if i + 1 <= time[d - 1]:
            nevek[j][i + 1] = 0
        if i + 2 <= time[d - 1]:
            if nevek[j][i + 2] in fix_all_set:
                pass
            else:
                nevek[j][i + 2] = WEIGHT1
        if i + 3 <= time[d - 1]:
            if nevek[j][i + 3] in fix_all_set:
                pass
            else:
                if nevek[j][i + 3] != WEIGHT1:
                    nevek[j][i + 3] = WEIGHT2

def fix_nappalos_wish(nevek, j, i, d, WEIGHT1, WEIGHT2):    # nevek == nevek_nappalos
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    fix_all_set = {0, 6, 7, 8, 9, 'x', 'y', 'e', 'n'}
    fix_nappalos_set = {9, 'n'}
    fix_car_set = {6, 7, 8, 'e'}
    fix_free_set = {0, 'x', 'y'}
    for k in range(len(nevek)):
        for l in range(1, time[0]):
            nevek[k][l] = float(nevek[k][l])
    if nevek[j][i] in fix_free_set:
        nevek[j][i] = 0
    elif nevek[j][i] in fix_nappalos_set:
        nevek[j][i] = 9
        if i - 1 >= time[0]:
            if nevek[j][i - 1] in fix_all_set:
                pass
            else:
                nevek[j][i - 1] = WEIGHT1
        if i - 2 >= time[0]:
            if nevek[j][i - 2] in fix_all_set:
                pass
            else:
                if nevek[j][i - 2] != WEIGHT1:
                    nevek[j][i - 2] = WEIGHT2
        if i + 1 <= time[d - 1]:
            if nevek[j][i + 1] in fix_all_set:
                pass
            else:
                nevek[j][i + 1] = WEIGHT1
        if i + 2 <= time[d - 1]:
            if nevek[j][i + 2] in fix_all_set:
                pass
            else:
                if nevek[j][i + 2] != WEIGHT1:
                    nevek[j][i + 2] = WEIGHT2
    elif nevek[j][i] in fix_car_set:    # BÁRMELYIK 24-ES KOCSIRA VAN BEOSZTÁS
        nevek[j][i] = 0                 # NAPPALOS SZEMPONTJÁBÓL CSAK KIHÚZZUK
        if i - 1 >= time[0]:
            if nevek[j][i - 1] in fix_all_set:
                pass
            else:
                nevek[j][i - 1] = WEIGHT1
        if i - 2 >= time[0]:
            if nevek[j][i - 2] in fix_all_set:
                pass
            else:
                if nevek[j][i - 2] != WEIGHT1:
                    nevek[j][i - 2] = WEIGHT2
        if i + 1 <= time[d - 1]:
            nevek[j][i + 1] = 0
        if i + 2 <= time[d - 1]:
            if nevek[j][i + 2] in fix_all_set:
                pass
            else:
                nevek[j][i + 2] = WEIGHT1
        if i + 3 <= time[d - 1]:
            if nevek[j][i + 3] in fix_all_set:
                pass
            else:
                if nevek[j][i + 3] != WEIGHT1:
                    nevek[j][i + 3] = WEIGHT2

def check_prog(nevek, d):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    for i in time:  # DÁTUMOKON MEGY VÉGIG
        for k in (6, 7, 8):  # KOCSIKON MEGY VÉGIG
            s = 0
            for j in range(len(nevek)):
                if nevek[j][i] == k:
                    s = s + 1  # K KOCSIRA BEOSZTOTTAK SZÁMA
            if s != 1:
                return 0
    return 1

def check_nappalos_prog(nevek_nappalos, d, not_nappalos):
    time = list(range(len(nevek_nappalos[0]) - d, len(nevek_nappalos[0])))
    for i in time:  # DÁTUMOKON MEGY VÉGIG
        if i in not_nappalos:
            pass
        else:
            s = 0
            for j in range(len(nevek_nappalos)):
                if nevek_nappalos[j][i] == 9:
                    s = s + 1
            if s != 1:
                return 0
    return 1

def basic_possibility_check(nevek, d, not_nappalos, IFNAPPALOS):
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    FLAG = 1  # NEM ADOTT-E HIBÁT AZ ELLENŐRZÉS VALAHOL

    # 1. ELLENŐRZÉS: NEM LETT-E EGY NAPRA TÖBB FIX NAP BEÍRVA UGYANARRA A KOCSIRA
    #                ÉS NINCS-E OLYAN NAP, AHOVA NEM LEHET BEOSZTANI SENKIT
    for i in time:
        if IFNAPPALOS == 1:
            if i in not_nappalos:
                continue
        zero = 0
        six = 0
        seven = 0
        eight = 0
        nine = 0
        for j in range(len(nevek)):  # MINDEN NAPON VÉGIGPÁSZTÁZZA A KÉRÉSEKET
            if nevek[j][i] == 0:
                zero += 1
            elif nevek[j][i] == 6:
                six += 1
            elif nevek[j][i] == 7:
                seven += 1
            elif nevek[j][i] == 8:
                eight += 1
            elif nevek[j][i] == 9:
                nine += 1
        if zero == len(nevek):
            if IFNAPPALOS == 1:
                print(i - (time[0] - 1), 'napra nem lehet beosztani senkit nappalosra.')
            else:
                print(i - (time[0] - 1), 'napra nem lehet beosztani senkit 24-es kocsira.')
            FLAG = 0
        if six > 1:
            print(i - (time[0] - 1), 'napra ketten is be lettek írva esetre.')
            FLAG = 0
        if seven > 1:
            print(i - (time[0] - 1), 'napra ketten is be lettek írva 7-esre.')
            FLAG = 0
        if eight > 1:
            print(i - (time[0] - 1), 'napra ketten is be lettek írva 8-asra.')
            FLAG = 0
        if nine > 1:
            print(i - (time[0] - 1), 'napra ketten is be lettek írva nappalosra.')
            FLAG = 0

    # 2. ELLENŐRZÉS: NEM LETT-E TÖBB FIX NAP MEGADVA, MINT AHÁNY MŰSZAK KIOSZTHATÓ AZ ADOTT EMBERNEK
    # MINDEN EMBERT VÉGIGPÁSZTÁZUNK, MEGNÉZZÜK, HOGY BEOSZTHATÓ-E ANNYI NAPRA, AMENNYIT KAPNA
    for j in range(len(nevek)):
        s_nappalos = 0           # FIX MŰSZAKOKAT SZÁMLÁLJA
        s_24 = 0
        for i in time:
            if nevek[j][i] > 1 and nevek[j][i] < 9:
                s_24 += 1
            if nevek[j][i] == 9:
                s_nappalos += 1
        # NAPPALOSNAK ÉS 24-ES KOCSIKNAK MÁSHOL VAN A MŰSZAKSZÁMA
        if IFNAPPALOS == 1:
            if nevek[j][2] > 0:
                if s_nappalos > nevek[j][2]:
                    FLAG = 0
                    print(nevek[j][0], 'nappalos kocsira több nap lett megadva, mint ahány műszakra beosztható.')
        if nevek[j][1] > 0:
            if s_24 > nevek[j][1]:
                FLAG = 0
                print(nevek[j][0], '24-es kocsira több nap lett megadva, mint ahány műszakra beosztható.')

    # 3. ELLENŐRZÉS: ELMÉLETBEN VAN-E ANNYI MUNKANAP, HOGY BE LEHESSEN OSZTANI (CSAK 24)
    if IFNAPPALOS != 1:
        s = 0  # MAXIMÁLISAN BEOSZTHATÓ NAPOKAT SZÁMLÁLJA
        toggle = 0  # KAPCSOLÓ NAPOK ÁTUGRÁSÁRA FOR CIKLUSBAN
        for j in range(len(nevek)):
            s = 0
            for i in time:
                if toggle == 1:
                    toggle = 0
                else:
                    if nevek[j][i] != 0:
                        s += 1
                        toggle = 1  # ÁT KELL LÉPNI A KÖVETKEZŐ NAPOT
                if s == nevek[j][1]:  # HA ELÉRTÜK A MEGADOTT NAPOKAT, AKKOR TOVÁBBLÉPHETÜNK
                    break
                if i == time[-1]:
                    FLAG = 0
                    print(nevek[j][0], 'a megadott feltételekkel nem lehet beosztani.')
    if FLAG == 0:
        return 0
    else:
        return 1

def compare(nevek, wish, d):
    time = list(range(len(wish[0]) - d, len(wish[0])))
    p = len(wish[0]) - d - 1
    OK = 1  # JÓ-E AZ ÖSSZEHASONLÍTÁS
    for j in range(len(wish)):
        for i in time:
            if wish[j][i] == 0:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem kapta meg a szabadnapot', i - p, 'napon.')
                    OK = 0
            if wish[j][i] == 6:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem lett beosztva esetre', i - p, 'napon.')
                    OK = 0
            if wish[j][i] == 7:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem lett beosztva 7-esre', i - p, 'napon.')
                    OK = 0
            if wish[j][i] == 8:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem lett beosztva 8-asra', i - p, 'napon.')
                    OK = 0
            if wish[j][i] == 9:
                if nevek[j][i] != wish[j][i]:
                    print('Hiba: ', wish[j][0], 'nem lett beosztva nappalosra', i - p, 'napon.')
                    OK = 0
    if OK == 1:
        print('Kérelmek rendben.')

def niceness(nevek, d):
    nice = 0
    time = list(range(len(nevek[0]) - d, len(nevek[0])))
    i1 = 0
    i2 = 0
    i3 = 0
    diff1 = 0
    diff2 = 0
    for j in range(len(nevek)):
        for i in time:
            if nevek[j][i] > 1:
                i3 = i2
                i2 = i1
                i1 = i
                if i2 > 0:
                    diff1 = i1 - i2
                    if diff1 == 2:
                        nice -= 15
                    elif diff1 == 3:
                        nice += 25
                    elif diff1 == 4:
                        nice += 40
                    elif diff1 == 5:
                        nice += 55
                    elif diff1 == 6:
                        nice += 60
                    else:
                        nice += 65
                if i3 > 0:
                    diff2 = i1 - i3
                    if diff2 == 4:
                        nice -= 40
                    elif diff2 == 5:
                        nice -= 20
                    elif diff2 == 6:
                        nice -= 5
                    elif diff2 == 7:
                        nice += 15
                    elif diff2 == 8:
                        nice += 20
                    elif diff2 == 9:
                        nice += 30
                    elif diff2 == 10:
                        nice += 45
                    elif diff2 == 11:
                        nice += 50
                    else:
                        nice += 55
    c = 0
    for j in range(len(nevek)):
        for i in time:
            if i >= time[6]:
                c = count(nevek,j,i-6,i)
                if c == 4:
                    nice -= 40
                elif c == 3:
                    nice -= 15
                elif c == 2:
                    nice += 25
                elif c == 1:
                    nice += 20
                elif c == 0:
                    nice -= 80
    return nice

def count(nevek,j, i_begin, i_end):
    s = 0
    for i in range(i_begin, i_end + 1):
        if nevek[j][i] > 1:
            s += 1
    return s

def main():
    # MUNKATÖMBÖK LÉTREHOZÁSA KEZD
    print('Szeretné importálni a kéréseket?')
    # i/n BEKÉRÉSE
    s = str(input('i/n: '))
    a = 0
    if s == 'i' or s == 'I':
        a = 1
    if s == 'n' or s == 'N':
        a = 1
    while a != 1:
        s = str(input('i/n: '))
        if s == 'i' or s == 'I':
            a = 1
        if s == 'n' or s == 'N':
            a = 1
    # BEKÉRÉS VÉGE

    if s == 'n' or s == 'N':
        ### ### ### ÁPOLÓK VAGY GÉPKOCSIVEZETŐK
        a = 0
        s = input('Ápolóknak vagy gépkocsivezetőknek legyen a beosztás? \na/g: ')
        if s == 'a' or s == 'A':
            a = 1
        if s == 'g' or s == 'G':
            a = 1
        while a != 1:
            s = str(input('a/g: '))
            if s == 'a' or s == 'A':
                a = 1
            if s == 'g' or s == 'G':
                a = 1
        ### ### ### PARAMÉTEREK
        WEIGHT1 = 0.1
        WEIGHT2 = 0.4
        GEN_MAX = 1000
        if s == 'a' or s == 'A':
            #                              ESET  7-ES  8-AS
            nevek = (['Bozsó Zs.   ', 0, 0, 1.0, 0.00, 0.00],
                     ['Medvácz P.  ', 0, 0, 1.0, 0.00, 0.00],
                     ['Závodni A.  ', 0, 0, 0.5, 0.01, 0.49],
                     ['Fehérvári K.', 0, 0, 0.0, 0.90, 0.10],
                     ['Hadar V.    ', 0, 0, 0.0, 0.70, 0.30],
                     ['Magyar B.   ', 0, 0, 0.0, 0.90, 0.10],
                     ['Pula D.     ', 0, 0, 0.0, 0.99, 0.01],
                     ['Szabó B.    ', 0, 0, 0.4, 0.20, 0.40],
                     ['Ács Á.      ', 0, 0, 0.4, 0.50, 0.10],
                     ['Kelemen L.  ', 0, 0, 0.0, 0.01, 0.99],
                     ['Csapó M.    ', 0, 0, 0.3, 0.30, 0.40],
                     ['B. Angyal G.', 0, 0, 0.5, 0.49, 0.01],
                     ['Závori P.   ', 0, 0, 0.0, 0.30, 0.70],
                     ['Molnár Z.   ', 0, 0, 0.0, 0.30, 0.70],
                     ['Várföldi L. ', 0, 0, 0.0, 0.01, 0.99],
                     ['Farkas P.   ', 0, 0, 0.5, 0.01, 0.49])
        else:
            #                             ESET  7-ES  8-AS
            nevek = (['Nagy L.    ', 0, 0, 0.8, 0.01, 0.19],
                     ['Szabó A.   ', 0, 0, 1.0, 0.00, 0.00],
                     ['Turbók D.  ', 0, 0, 0.0, 0.40, 0.60],
                     ['Molnár A.  ', 0, 0, 0.0, 0.01, 0.99],
                     ['Knapp Z.   ', 0, 0, 1.0, 0.00, 0.00],
                     ['Takács Gy. ', 0, 0, 1.0, 0.00, 0.00],
                     ['Mezei R.   ', 0, 0, 0.0, 0.80, 0.20],
                     ['Varga D.   ', 0, 0, 1.0, 0.80, 0.20],
                     ['Ruzsa L.   ', 0, 0, 1.0, 0.40, 0.60],
                     ['Molnár G.  ', 0, 0, 1.0, 0.00, 0.00],
                     ['Szécsi P.  ', 0, 0, 0.0, 0.01, 0.99],
                     ['Babos A.   ', 0, 0, 0.3, 0.45, 0.25],
                     ['Péntek A.  ', 0, 0, 0.2, 0.50, 0.30],
                     ['Kalocsai M.', 0, 0, 0.4, 0.20, 0.40],
                     ['Aminger M. ', 0, 0, 0.0, 0.99, 0.01],
                     ['Szabó R.   ', 0, 0, 0.0, 0.60, 0.40])
        p = len(nevek[0]) - 1  # PARAMÉTEREK SZÁMA
        # P1 = SZOLGÁLATI NAPOK SZÁMA
        # P2 = NAPPALOS KOCSI MŰSZAKJAI (HA KELL)
        # P3 = ESETKOCSI EGYÜTTHATÓJA
        # P4 = NAPPALOS 8-AS  EGYÜTTHATÓJA
        # P5 = NAPPALOS 7-ES  EGYÜTTHATÓJA

        ### ### ### NAPOK SZÁMA
        a = 0
        while a == 0:
            try:
                d = int(input('Hány napos a hónap: '))
                if d < 26 or d > 33:
                    print('Legalább 25 és 34 között legyen.')
                else:
                    a = 1
            except:
                a = 0

        ### ### ### ELSŐ SZOMBAT
        a = 0
        while a == 0:
            try:
                w = int(input('Első szombat dátuma: '))
                if w < 1 or w > 7:
                    print('Ilyen könnyen nem lehet átverni!')
                else:
                    a = 1
            except:
                a = 0

        ### ### ### VAN-E NAPPALOS
        a = 0
        s = input('Van nappalos kocsi a hónapban? \ni/n: ')
        if s == 'i' or s == 'I':
            a = 1
            IFNAPPALOS = 1
        if s == 'n' or s == 'N':
            a = 1
            IFNAPPALOS = 0
        while a != 1:
            s = str(input('i/n: '))
            if s == 'i' or s == 'I':
                a = 1
                IFNAPPALOS = 1
            if s == 'n' or s == 'N':
                a = 1
                IFNAPPALOS = 0

        # DÁTUM INDEXEK
        # print( 'Első nap indexe', len(nevek[0])-d )
        # print( 'Utolsó nap indexe', len(nevek[0])-1 )

        ### ### ### nevek TÁBLÁZAT KIBŐVÍTÉSE ÉS 1-ESEKKEL FELTÖLTÉSE
        for i in range(len(nevek)):
            nevek[i].extend(list(range(d)))
            for j in range(d):
                nevek[i][p + j + 1] = 1

        ### ### ### NAPPALOS KOCSI MŰSZAKJAINAK A TÁBLÁZATA
            # MINDENKÉPPEN SZÜKSÉGES, HA NINCS NAPPALOS, AKKOR CSAK VIRTUÁLISAN ÍRJUK
        nevek_nappalos = list()
        nevek_nappalos = c.deepcopy(nevek)

        time = list(range(len(nevek[0]) - d, len(nevek[0])))

        ### ### ### HÉTVÉGÉK HALMAZAINAK LÉTREHOZÁSA
        sat = []
        sun = []
        if w == 7:
            sun.append(1)
        while w <= d:
            sat.append(w)
            if w != d:
                sun.append(w + 1)
            w += 7
        ### ### ### HÉTVÉGÉK EREDETI DÁTUMÁHOZ HALMAZOK LÉTREHOZÁSA
        sat_orig = set(sat)
        sun_orig = set(sun)
        ### ### ### TIME (DÁTUMOK) LISTÁBAN INDEXELÉSHEZ LISTA LÉTREHOZÁSA
        for i in range(len(sat)):
            sat[i] += (time[0] - 1)
        for i in range(len(sun)):
            sun[i] += (time[0] - 1)
        ### ### ### TIME (DÁTUMOK) HALMAZ LÉTREHOZÁSA A HÉTVÉGÉKNEK
        sat_set = set(sat)
        sun_set = set(sun)

        ### ### ### MINDEN KOCSIT TARTALMAZÓ HALMAZ
        all_set = {0, 6, 7, 8, 9, 'x', 'y', 'e', 'n'}

        ### ### ### TIME (DÁTUMOK)-HOZ HALMAZ LÉTREHOZÁSA AMIKORRA NEM KELL NAPPALOS KOCSI
        not_nappalos = set()
        not_nappalos = not_nappalos | sat_set
        not_nappalos = not_nappalos | sun_set

        ### ### ### MÓDOSÍTÁS BEKÉRÉS ALAPJÁN
        if IFNAPPALOS == 1:
            a = 0
            s = input('Nappalos kocsira hétvégén nem lesz műszak osztva. Kíván ezen változtatni? \ni/n: ')
            if s == 'i' or s == 'I':
                a = 1
            if s == 'n' or s == 'N':
                a = 1
            while a != 1:
                s = str(input('i/n: '))
                if s == 'i' or s == 'I':
                    a = 1
                if s == 'n' or s == 'N':
                    a = 1

            if s == 'i' or s == 'I':
                s = ''
                print('Napok megadása után "q" beadásával lehet továbblépni.')
                while s != 'q':
                    print('Amelyik napon mégis legyen nappalos: ', end='')
                    try:
                        s = int(input(s))
                        if s <= 0 or s > d:
                            print('Ilyen nap nincs!')
                            continue
                        else:
                            not_nappalos -= {s + p}
                    except ValueError:
                        if s != 'q':
                            print('Egész számot kérek vagy "q"-t a továbblépéshez!')
                s = ''
                while s != 'q':
                    print('Amelyik napon még ne legyen nappalos: ')
                    try:
                        s = int(input(s))
                        if s <= 0 or s > d:
                            print('Ilyen nap nincs!')
                            continue
                        else:
                            not_nappalos.add(s + p)
                    except ValueError:
                        if s != 'q':
                            print('Egész számot kérek vagy "q"-t a továbblépéshez!')

        ### ### ### KÉRÉSEK MEGADÁSA
        if IFNAPPALOS == 1:
            print('Kérések megadása egyesével: \n\tSimán a nap megadása azt eredményezi,\
hogy szabadnapot kér lelépés nélkül.\n\
\t1xx megadási mód: szabadnap kérelem, lelépéssel is jó. \n\t6xx megadási mód: fix nap kérés esetkocsira. \n\
\t7xx megadási mód: fix nap kérés 7-es kocsira. \n\t8xx megadási mód: fix nap kérés 8-as kocsira.\n\
\t9xx megadási mód: fix nap kérés nappalos kocsira.\n\t\
Ahol xx helyére a hónap megfelelő napja írandó.')
        else:
            print('Kérések megadása egyesével: \n\tSimán a nap megadása azt eredményezi,\
hogy szabadnapot kér lelépés nélkül.\n\
\t1xx megadási mód: szabadnap kérelem, lelépéssel is jó. \n\t6xx megadási mód: fix nap kérés esetkocsira. \n\
\t7xx megadási mód: fix nap kérés 7-es kocsira. \n\t8xx megadási mód: fix nap kérés 8-as kocsira.\n\t\
Ahol xx helyére a hónap megfelelő napja írandó.')
        print('Napok megadása után "q" beadásával lehet továbblépni.')
        s = ''
        for i in range(len(nevek)):
            while s != 'q':
                print(nevek[i][0], end=' ')
                s = input('kérés: ')
                try:
                    s = int(s)
                    OK = 0          # JÓ INPUTOT ADTAK-E MEG?
                    k = s // 100    # KOCSIK SZÁMA
                    if k == 0:      # SIMA NAPMEGADÁS = KÉRÉS LELÉPÉS NÉLKÜL
                        OK = 1
                    elif k == 1:    # KÉRÉS LELÉPÉSSEL
                        OK = 1
                    elif k == 6:    # FIX ESET
                        OK = 1
                    elif k == 7:    # FIX 7-ES
                        OK = 1
                    elif k == 8:    # FIX 8-AS
                        OK = 1
                    elif k == 9:    # FIX NAPPALOS
                    # BEADOTT SZÁM ELLENŐRZÉSEI
                        if IFNAPPALOS == 1:
                            OK = 1
                        else:
                            print('Nem jó az előtag, nincs nappalos kocsi kérve.')
                            continue
                    else:
                        print('Nem jó az előtag.')
                        continue
                    s = s % 100     # KÉRÉS NAPJA
                    if s <= d and s > 0:
                        pass
                    else:
                        print('Nincs olyan nap!')
                        continue

                    # BEADOTT SZÁM RÖGZÍTÉSE
                    # AZ ÁTLÁTHATÓSÁG KEDVÉÉRT NINCS FELTÉTELVIZSGÁLAT, MINDENKÉPPEN ÍRJUK A NAPPALOS KOCSI TÁBLÁZATÁT
                    if OK == 1:
                        if k == 0:
                            nevek[i][s + p] = 0
                            nevek_nappalos[i][s + p] = 0
                            if s + p - 1 >= time[0]:
                                nevek[i][s + p - 1] = 0
                        if k == 1:
                            nevek[i][s + p] = 0
                            nevek_nappalos[i][s + p] = 0
                        # 24-ES KOCSIK FIX MŰSZAKJAI
                        if k > 1 and k != 9:
                            # KRITÉRIUMOK: NEM LEHET 0, 6, 7, 8, 9 AMIT MÓDOSÍTANI AKARUNK
                            nevek[i][s + p] = k
                            nevek_nappalos[i][s + p] = 0
                            if s + p - 1 >= time[0]:
                                nevek[i][s + p - 1] = 0
                                if nevek_nappalos[i][s + p - 1] in all_set:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p - 1] = WEIGHT1
                            if s + p - 2 >= time[0]:
                                if nevek[i][s + p - 2] in all_set:
                                    pass
                                else:
                                    nevek[i][s + p - 2] = WEIGHT1
                                if nevek_nappalos[i][s + p - 2] in all_set:
                                    pass
                                elif nevek_nappalos[i][s + p - 2] == WEIGHT1:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p - 2] = WEIGHT2
                            if s + p - 3 >= time[0]:
                                if nevek[i][s + p - 3] in all_set:
                                    pass
                                elif nevek[i][s + p - 3] == WEIGHT1:
                                    pass
                                else:
                                    nevek[i][s + p - 3] = WEIGHT2
                            if s + p + 1 <= time[d - 1]:
                                nevek[i][s + p + 1] = 0
                                nevek_nappalos[i][s + p + 1] = 0
                            if s + p + 2 <= time[d - 1]:
                                if nevek[i][s + p + 2] in all_set:
                                    pass
                                else:
                                    nevek[i][s + p + 2] = WEIGHT1
                                if nevek_nappalos[i][s + p + 2] in all_set:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p + 2] = WEIGHT1
                            if s + p + 3 <= time[d - 1]:
                                if nevek[i][s + p + 3] in all_set:
                                    pass
                                elif nevek[i][s + p + 3] == WEIGHT1:
                                    pass
                                else:
                                    nevek[i][s + p + 3] = WEIGHT2
                                if nevek_nappalos[i][s + p + 3] in all_set:
                                    pass
                                elif nevek_nappalos[i][s + p + 3] == WEIGHT1:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p + 3] = WEIGHT2
                        # NAPPALOS KOCSI FIX MŰSZAKJAI
                        if k == 9:
                            # KRITÉRIUMOK: NEM LEHET 0, 6, 7, 8, 9 AMIT MÓDOSÍTANI AKARUNK
                            nevek_nappalos[i][s + p] = k
                            nevek[i][s + p] = 0
                            if s + p - 1 >= time[0]:
                                if nevek_nappalos[i][s + p - 1] in all_set:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p - 1] = WEIGHT1
                                nevek[i][s + p - 1] = 0
                            if s + p - 2 >= time[0]:
                                if nevek[i][s + p - 2] in all_set:
                                    pass
                                else:
                                    nevek[i][s + p - 2] = WEIGHT1
                                if nevek_nappalos[i][s + p - 2] in all_set:
                                    pass
                                elif nevek_nappalos[i][s + p - 2] == WEIGHT1:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p - 2] = WEIGHT2
                            if s + p - 3 >= time[0]:
                                if nevek[i][s + p - 3] in all_set:
                                    pass
                                elif nevek[i][s + p - 3] == WEIGHT1:
                                    pass
                                else:
                                    nevek[i][s + p - 3] = WEIGHT2
                            if s + p + 1 <= time[d - 1]:
                                if nevek[i][s + p + 1] in all_set:
                                    pass
                                else:
                                    nevek[i][s + p + 1] = WEIGHT1
                                if nevek_nappalos[i][s + p + 1] in all_set:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p + 1] = WEIGHT1
                            if s + p + 2 <= time[d - 1]:
                                if nevek[i][s + p + 2] in all_set:
                                    pass
                                elif nevek[i][s + p + 2] == WEIGHT1:
                                    pass
                                else:
                                    nevek[i][s + p + 2] = WEIGHT2
                                if nevek_nappalos[i][s + p + 2] in all_set:
                                    pass
                                elif nevek_nappalos[i][s + p + 2] == WEIGHT1:
                                    pass
                                else:
                                    nevek_nappalos[i][s + p + 2] = WEIGHT2
                except ValueError:
                    if s != 'q':
                        print('Egész számot kérek a megadott feltételeknek megfelelően vagy "q"-t a továbblépéshez!')
            s = ''

        ### ### ### HÉTVÉGÉKHEZ 0,00001-ES SZORZÓ BEÁLLÍTÁSA (CSAK 24-ES KOCSIKNAK)
        for j in range(len(nevek)):
            for i in sat:
                if nevek[j][i] > 1:
                    for k in sat:
                        if nevek[j][k] not in all_set:
                            nevek[j][k] = 0.00001
            for i in sun:
                if nevek[j][i] > 1:
                    for k in sun:
                        if nevek[j][k] not in all_set:
                            nevek[j][k] = 0.00001

        ### ### ### SZOLGÁLATI NAPOK KIOSZTÁSA
        service_tm(nevek, d)
        if IFNAPPALOS == 1:
            service_tm_nappalos(nevek_nappalos, d, not_nappalos)

        ### ### ### SZOLGÁLATI NAPOK MÓDOSÍTÁSA
        # 24-ES KOCSIKRA
        s = ''
        k = ''
        service = 0
        if IFNAPPALOS == 1:
            print('\nSzeretné változtatni a kiosztandó szolgálati napok számát a 24-es kocsikra vonatkozóan \
(összes kiosztandó nap, fixen megadottakkal együtt, 0 is írható)?')
        else:
            print('\nSzeretné változtatni a kiosztandó szolgálati napok számát (összes kiosztandó nap, \
fixen megadottakkal együtt, 0 is írható)?')
        for j in range(len(nevek)):
            print('{:<13}{:>1}'.format(nevek[j][0], ':'), end=' ')
            print(nevek[j][1])
        for j in range(len(nevek)):
            service = service + nevek[j][1]
        print('Összes:', service)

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

        if service != d * 3:
            service = 0
            s = 'i'
            print('\n\nValami nem jó a szolgálati napok számával.')
            for j in range(len(nevek)):
                print('{:<13}{:>1}'.format(nevek[j][0], ':'), end=' ')
                print(nevek[j][1])
        while s == 'i':
            print('Sorban módosítsa a szolgálati napok számát úgy, hogy az összegük kiadja \
a hónap napjainak számának háromszorosát.\n\
A "q" beadásával léphet tovább.')
            for j in range(len(nevek)):
                while k != 'q':
                    print('{:<13}{:>1}'.format(nevek[j][0], ':'), end=' ')
                    print(nevek[j][1], end='\t')
                    k = input('Változtatás: ')
                    try:
                        k = int(k)
                        nevek[j][1] = k
                        k = 'q'
                    except ValueError:
                        if k != 'q':
                            print('Egész számot kérek vagy "q"-t továbblépéshez!')
                k = ''
            service = 0
            for j in range(len(nevek)):
                service = service + nevek[j][1]
            if service != d * 3:
                print('\nValami nem jó a szolgálati napok számával.')
                if d * 3 > service:
                    print('Összes műszak:', service, '\t\tHiányzik:', d * 3 - service, 'műszak.')
                else:
                    print('Összes műszak:', service, '\t\tTöbb van:', service - d * 3, 'műszakkal.')
                for j in range(len(nevek)):
                    print('{:<13}{:>1}'.format(nevek[j][0], ':'), end=' ')
                    print(nevek[j][1])
                print('')
            else:
                s = 'n'

        # NAPPALOS KOCSI SZOLGÁLATI NAPJAINAK MÓDOSÍTÁSA
        if IFNAPPALOS == 1:
            s = ''
            k = ''
            service = 0
            print('\nSzeretné változtatni a kiosztandó szolgálati napok számát a nappalos kocsira vonatkozóan \
(összes kiosztandó nap, fixen megadottakkal együtt, 0 is írható)?')
            for j in range(len(nevek)):
                print('{:<13}{:>1}'.format(nevek_nappalos[j][0], ':'), end=' ')
                print(nevek_nappalos[j][2])
            for j in range(len(nevek_nappalos)):
                service = service + nevek_nappalos[j][2]
            print('Összes:', service)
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
            if service != d - len(not_nappalos):
                service = 0
                s = 'i'
                print('\n\nValami nem jó a szolgálati napok számával.')
                for j in range(len(nevek_nappalos)):
                    print('{:<13}{:>1}'.format(nevek_nappalos[j][0], ':'), end=' ')
                    print(nevek_nappalos[j][2])
            while s == 'i':
                print('Sorban módosítsa a szolgálati napok számát úgy, hogy az összegük kiadja \
a hónap munkanapjainak a számát.\n\
A "q" beadásával léphet tovább.')
                for j in range(len(nevek_nappalos)):
                    while k != 'q':
                        print('{:<13}{:>1}'.format(nevek_nappalos[j][0], ':'), end=' ')
                        print(nevek_nappalos[j][2], end='\t')
                        k = input('Változtatás: ')
                        try:
                            k = int(k)
                            nevek_nappalos[j][2] = k
                            k = 'q'
                        except ValueError:
                            if k != 'q':
                                print('Egész számot kérek vagy "q"-t a továbblépéshez!')
                    k = ''
                service = 0
                for j in range(len(nevek_nappalos)):
                    service = service + nevek_nappalos[j][2]
                if service != d - len(not_nappalos):
                    print('\nValami nem jó a szolgálati napok számával.')
                    if d - len(not_nappalos) > service:
                        print('Összes műszak:', service, '\t\tHiányzik:', d - len(not_nappalos) - service, 'műszak.')
                    else:
                        print('Összes műszak:', service, '\t\tTöbb van:', service - (d - len(not_nappalos)), 'műszakkal.')
                    for j in range(len(nevek)):
                        print('{:<13}{:>1}'.format(nevek_nappalos[j][0], ':'), end=' ')
                        print(nevek_nappalos[j][2])
                    print('')
                else:
                    s = 'n'

        # AKIKNEK NEM KÉRTEK SZOLGÁLATI NAPOT, AZOKNAK A NAPJAINAK A KINULLÁZÁSA
        for j in range(len(nevek)):
            if nevek[j][1] == 0:
                for i in time:
                    nevek[j][i] = 0
            if IFNAPPALOS == 1:
                if nevek_nappalos[j][2] == 0:
                    for i in time:
                        nevek_nappalos[j][i] = 0

    if s == 'i' or s == 'I':
        print('Ápolóknak vagy gépkocsivezetőknek legyen a beosztás?')
        s = input('a/g: ')
        a = 0
        if s == 'a' or s == 'A':
            a = 1
        if s == 'g' or s == 'G':
            a = 1
        while a != 1:
            s = str(input('a/g: '))
            if s == 'a' or s == 'A':
                a = 1
            if s == 'g' or s == 'G':
                a = 1
        if s == 'a' or s == 'A':
            try:
                workbook = load_workbook(filename="./keresek_map.xlsx")
            except:
                input('Nem található a keresek_map.xlsx file.')
                return 0
        else:
            try:
                workbook = load_workbook(filename="./keresek_gkv.xlsx")
            except:
                input('Nem található a keresek_gkv.xlsx file.')
                return 0
        # ELSŐ SHEET
        worksheet = workbook.worksheets[0]
        # 2D-S LISTÁVÁ KONVERTÁLÁS
        row_list = []
        for r in worksheet.rows:
            column = [cell.value for cell in r]
            row_list.append(column)

        ### ### ### ESZENCIÁLIS ADATOK KIOLVASÁSA
        d = int(row_list[0][1])
        IFNAPPALOS = int(row_list[2][1])
        WEIGHT1 = float(row_list[3][1])
        WEIGHT2 = float(row_list[4][1])
        GEN_MAX = int(row_list[5][1])
        nevek = list(range(len(row_list) - 8))
        for i in range(len(nevek)):
            nevek[i] = list(range(d + 6))
        for i in range(len(nevek)):
            for j in range(len(nevek[i])):
                nevek[i][j] = row_list[i + 7][j]
        # PARAMÉTEREK SZÁMA (NEVEK ÉS BEOSZTÁSOK KÖZÖTTI OSZLOPOK SZÁMA)
        p = len(nevek[0]) - 1 - d
        time = list(range(len(nevek[0]) - d, len(nevek[0])))
        # EXCEL TÁBLÁZAT UTOLSÓ SORA: KELL-E VALAMELYIK NAPRA NAPPALOS VAGY ÉPPEN PLUSZ NAPON KIVENNI
        time_celeb = list(range(len(nevek[0]) - d, len(nevek[0])))
        for i in range(len(time_celeb)):
            time_celeb[i] = row_list[-1][i + 6]

        ### ### ### HÉTVÉGÉK DÁTUMAINAK GENERÁLÁSA KEZD.
        w = row_list[1][1]
        sat = []
        sun = []
        if w == 7:
            sun.append(1)
        while w <= d:
            sat.append(w)
            if w != d:
                sun.append(w + 1)
            w += 7
        # HÉTVÉGÉK EREDETI DÁTUMÁHOZ HALMAZOK LÉTREHOZÁSA
        sat_orig = set(sat)
        sun_orig = set(sun)
        # TIME (DÁTUMOK) LISTÁBAN INDEXELÉSHEZ LISTA LÉTREHOZÁSA
        for i in range(len(sat)):
            sat[i] += (time[0]-1)
        for i in range(len(sun)):
            sun[i] += (time[0]-1)
        # TIME (DÁTUMOK) HALMAZ LÉTREHOZÁSA A HÉTVÉGÉKNEK
        sat_set = set(sat)
        sun_set = set(sun)

        ### ### ### TIME (DÁTUMOK)-HOZ HALMAZ LÉTREHOZÁSA AMIKORRA NEM KELL NAPPALOS KOCSI
        not_nappalos = set()
        not_nappalos = not_nappalos | sat_set
        not_nappalos = not_nappalos | sun_set
        for i in range(len(time_celeb)):
            if time_celeb[i] == 0:
                not_nappalos.add(i + 6)
            elif time_celeb[i] == 1:
                not_nappalos -= {i + 6}

        ### ### ### KOCSIKAT ÉS EGYÉB JELÖLÉSEKET TARTALMAZÓ HALMAZOK
        all_set = {0, 6, 7, 8, 9, 'x', 'y', 'e', 'n'}

        ### ### ### TÁBLÁZAT KITÖLTÉSE
        for j in range(len(nevek)):
            for i in time:
                if nevek[j][i] not in all_set:
                    nevek[j][i] = 1

        ### ### ### VIRTUÁLISAN KÜLÖN KEZELÜNK A NAPPALOS KOCSI BEOSZTÁSÁHOZ EGY TÁBLÁZATOT
            # MEGFELELŐ HELYEKEN ÖSSZEFÉSÜLJÜK AZ EREDETIVEL
        if IFNAPPALOS == 1:
            nevek_nappalos = list()
            nevek_nappalos = c.deepcopy(nevek)
            # KÉRÉSEK RÖGZÍTÉSE
            for j in range(len(nevek)):
                for i in time:
                    fix_nappalos_wish(nevek_nappalos, j, i, d, WEIGHT1, WEIGHT2)
            # AZOK A NAPOK, AMIKRE NEM KELL NAPPALOS KOCSI
            for i in time:
                if i in not_nappalos:
                    for j in range(len(nevek_nappalos)):
                        nevek_nappalos[j][i] = 0
            # MŰSZAKOK KIOSZTÁSA
            if service_tm_nappalos(nevek_nappalos, d, not_nappalos) == 0:
                niceprint(nevek_nappalos, d, 2, 1)
                input()
                return 0

        ### ### ### KÉRÉSEK RÖGZÍTÉSE (ALAP NEVEK)
        for j in range(len(nevek)):
            for i in time:
                fix_wish(nevek, j, i, d, WEIGHT1, WEIGHT2)

        ### ### ### HÉTVÉGÉKHEZ 0,00001-ES SZORZÓ BEÁLLÍTÁSA (CSAK 24-ES KOCSIKNAK)
        for j in range(len(nevek)):
            for i in sat:
                if nevek[j][i] > 1:
                    for k in sat:
                        if nevek[j][k] not in all_set:
                            nevek[j][k] = 0.00001
            for i in sun:
                if nevek[j][i] > 1:
                    for k in sun:
                        if nevek[j][k] not in all_set:
                            nevek[j][k] = 0.00001

        ### ### ### MŰSZAKOK KIOSZTÁSA (ALAP NEVEK)
        service_tm(nevek, d)

    if IFNAPPALOS == 1:
        print('\nEzek a kérések (fixen megadott nappalos kocsi műszakok szabadnapként jelennek meg):')
    else:
        print('\nEzek a kérések:')
    niceprint(nevek, d, 2, 0)

    if IFNAPPALOS == 1:
        print('\nNappalos kocsi kérései:')
        niceprint(nevek_nappalos, d, 2, 1)

    ### ### ### ALAP ELLENŐRZÉS
    if basic_possibility_check(nevek, d, not_nappalos, 0) == 0:
        # ATTÓL, HOGY MÉG HIBA VAN A 24-ES KOCSIKKAL NÉZZE MEG, HOGY A NAPPALOS RENDBEN VAN-E
        if IFNAPPALOS == 1:
            basic_possibility_check(nevek_nappalos, d, not_nappalos, 1)
        input('')
        return 0
    if IFNAPPALOS == 1:
        if basic_possibility_check(nevek_nappalos, d, not_nappalos, 1) == 0:
            input('')
            return 0

    ### ### ### SZOLGÁLATI NAPOK MÓDOSÍTÁSA: FIX NAPOKKAL CSÖKKENTÉS
    for j in range(len(nevek)):
        for i in time:
            if nevek[j][i] > 1:
                nevek[j][1] -= 1
            if IFNAPPALOS == 1:
                if nevek_nappalos[j][i] > 1:
                    nevek_nappalos[j][2] -= 1
    ### ### ### ELLENŐRZÉS, HOGY NEM OSZTOTTÁK-E KI VALAKINEK AZ ÖSSZES MŰSZAKJÁT
    for j in range(len(nevek)):
        if nevek[j][1] == 0:
            for i in time:
                if nevek[j][i] <= 1:
                    nevek[j][i] = 0
        if IFNAPPALOS == 1:
            if nevek_nappalos[j][2] == 0:
                for i in time:
                    if nevek_nappalos[j][i] <= 1:
                        nevek_nappalos[j][i] = 0

    ### ### ### KÍVÁNSÁGOK RÖGZÍTÉSE
    wish = list()
    wish = c.deepcopy(nevek)

    if IFNAPPALOS == 1:
        wish_nappalos = list()
        wish_nappalos = c.deepcopy(nevek_nappalos)

    ### ### ### GENERÁLÁSHOZ VÁLTOZÓK
    h = 0                                   # AMÍG NEM 1 ADDIG NEM JÓ A GENERÁLÁS A 24-ES KOCSIKNAK
    h_fin = 0                               # AMÍG NEM 1 ADDIG NEM JÓ A GENERÁLÁS
    nevek_tmp = list()                      # ÁTMENETI TÁBLÁZAT
    nevek_nappalos_tmp = list()             # ÁTMENETI TÁBLÁZAT NAPPALOSNAK (MINDENKÉPPEN KELL)
    nevek_nice = list()                     # LEGJOBB GENERÁLÁST MENTJÜK IDE
    nice = -100000                          # BEOSZTÁSOK ÉRTÉKELÉSE
    nice_tmp = 0                            # BEOSZTÁSOK ÉRTÉKELÉSÉNEK ÁTMENETI VÁLTOZÓJA
    nice_fin = 0                            # MEGMUTATJA, HOGY MÁR VAN GENERÁLVA BEOSZTÁS
    tmp = list(range(len(nevek)))           # ÁTMENETI TÖMB SORSOLÁSHOZ 1 NAPHOZ
    g = 0                                   # GENERÁLÁSOK SZÁMLÁLÓJA
    GEN_MAX                                 # GENERÁLÁSOK MAXIMUMA (KORÁBBAN BEOLVASVA)
    s = 0                                   # GENERÁLÁS STÁTUSZÁHOZ
    save = 0                                # MENTÉSEK SZÁMOZÁSÁHOZ
    IFSAVE = 0                              # LESZ-E MENTÉS

    print('\nGenerálás:', '.'*10, end='')
    sys.stdout.flush()
    while h_fin == 0:
        g += 1
        ### ### GENERÁLÁS FOLYAMATÁHOZ KIÍRÁS
        if g % (GEN_MAX / 10) == 0:
            s = int(g/(GEN_MAX / 10))
            print('\rGenerálás:', '|'*s+'.'*(10-s), end='')
            sys.stdout.flush()
        if g > GEN_MAX:
            print('\nNem sikerült beosztást írnom. Lehet, hogy a megadott feltételekkel nem lehet beosztást készíteni \
vagy csak nem próbálkozhattam elég ideig.\n˘\\_(°.°)_/˘\nGenerálások száma:', g)
            break
        e = 1                        # SORSOLÁS PARAMÉTERE
        p_tmp = 2                    # KOCSIKHOZ TARTOZÓ PARAMÉTER MUTATÓJA/INDEXE (EXCEL TÁBLÁZATBAN)
        nevek_tmp = c.deepcopy(wish) # ÁTMENETI TÁBLÁZAT MÁSOLÁSA: INICIALIZÁLÁS
        if IFNAPPALOS == 1:          # NAPPALOS ÁTMENETI TÁBLÁZAT MÁSOLÁSA: INICIALIZÁLÁS
            nevek_nappalos_tmp = c.deepcopy(wish_nappalos)
        else:
            nevek_nappalos_tmp = c.deepcopy(nevek)
        for k in (6, 7, 8):  # KOCSIK
            p_tmp += 1
            for i in time:
                for j in range(len(tmp)):
                    if nevek_tmp[j][i] == 6:  # HA MÁR VALAKI BE VAN OSZTVA, AKKOR KISZEDJÜK
                        tmp[j] = 0
                    elif nevek_tmp[j][i] == 7:
                        tmp[j] = 0
                    elif nevek_tmp[j][i] == 8:
                        tmp[j] = 0
                    elif nevek_tmp[j][i] == 9:
                        tmp[j] = 0
                    else:
                        tmp[j] = nevek_tmp[j][i] * nevek_tmp[j][p_tmp]
                    if nevek_tmp[j][i] == k:    # HA MÁR VALAKI BE VAN OSZTVA AZ ADOTT KOCSIRA,
                        tmp[j] = k              # AUTOMATIKUSAN Ő FOGJA KAPNI A MŰSZAKOT
                        nevek_tmp[j][1] += 1
                e = draw(tmp, k)
                if e == -1:
                    break
                nevek_tmp[e][i] = k  # k KOCSIK SZÁMA
                nevek_nappalos_tmp[e][i] = 0
                nevek_tmp[e][1] -= 1
                ### ### KÖVETKEZŐ NAPOKHOZ SÚLYOK BEÁLLTÁSA
                if i + 1 <= time[-1]:
                    nevek_tmp[e][i + 1] = 0
                    nevek_nappalos_tmp[e][i + 1] = 0
                if i + 2 <= time[-1]:
                    if nevek_tmp[e][i + 2] in all_set:
                        pass
                    else:
                        nevek_tmp[e][i + 2] = WEIGHT1
                    if nevek_nappalos_tmp[e][i + 2] in all_set:
                        pass
                    else:
                        nevek_nappalos_tmp[e][i + 2] = WEIGHT1
                if i + 3 <= time[-1]:
                    if nevek_tmp[e][i + 3] in all_set:
                        pass
                    elif nevek_tmp[e][i + 3] == WEIGHT1:
                        pass
                    else:
                        nevek_tmp[e][i + 3] = WEIGHT2
                    if nevek_nappalos_tmp[e][i + 3] in all_set:
                        pass
                    elif nevek_nappalos_tmp[e][i + 3] == WEIGHT1:
                        pass
                    else:
                        nevek_nappalos_tmp[e][i + 3] = WEIGHT2
                ### ### VISSZAFELÉ IS BEÁLLÍTJUK A SÚLYOKAT, HOGY A KÖVETKEZŐ KOCSI GENERÁLÁSÁNÁL FIGYELEMBE LEHESSEN VENNI
                if i - 1 >= time[0]:
                    nevek_tmp[e][i - 1] = 0
                    if nevek_nappalos_tmp[e][i - 1] in all_set:
                        pass
                    else:
                        nevek_tmp[e][i - 1] = WEIGHT1
                if i - 2 >= time[0]:
                    if nevek_tmp[e][i - 2] in all_set:
                        pass
                    else:
                        nevek_tmp[e][i - 2] = WEIGHT1
                    if nevek_nappalos_tmp[e][i - 2] in all_set:
                        pass
                    elif nevek_nappalos_tmp[e][i - 2] == WEIGHT1:
                        pass
                    else:
                        nevek_nappalos_tmp[e][i - 2] = WEIGHT2
                if i - 3 >= time[0]:
                    if nevek_tmp[e][i - 3] in all_set:
                        pass
                    elif nevek_tmp[e][i - 3] == WEIGHT1:
                        pass
                    else:
                        nevek_tmp[e][i - 3] = WEIGHT2
                ### ### HA HÉTVÉGE, AKKOR A TOVÁBBIAK ESÉLYÉNEK CSÖKKENTÉSE
                if i in sat_set:
                    for l in sat:
                        if nevek[e][l] in all_set:
                            pass
                        else:
                            nevek[e][l] = 0.00001
                if i in sun_set:
                    for l in sun:
                        if nevek[e][l] in all_set:
                            pass
                        else:
                            nevek[e][l] = 0.00001
                ### ### Ellenőrzés, hogy elég napot kapott-e
                if nevek_tmp[e][1] == 0:
                    for l in time:
                        if nevek_tmp[e][l] <= 1:
                            nevek_tmp[e][l] = 0
            if e == -1:
                break
        if e == -1:
            if g < GEN_MAX or nice_fin == 0:
                continue
        if g < GEN_MAX or nice_fin == 0:
            h = check_prog(nevek_tmp, d)
        else:
            h = 1
        if IFNAPPALOS == 1:
            if h == 1:
                for i in time:
                    if i in not_nappalos:
                        pass
                    else:
                        for j in range(len(tmp)):
                            if nevek_nappalos_tmp[j][i] == 9:   # HA MÁR VALAKI BE VAN OSZTVA AZ ADOTT KOCSIRA,
                                tmp[j] = 9                      # AUTOMATIKUSAN Ő FOGJA KAPNI A MŰSZAKOT
                                nevek_nappalos_tmp[j][2] += 1
                            else:
                                tmp[j] = nevek_nappalos_tmp[j][i]
                        e = draw(tmp, 9)
                        if e == -1:
                            break
                        nevek_nappalos_tmp[e][i] = 9
                        nevek_nappalos_tmp[e][2] -= 1
                        ### ### KÖVETKEZŐ NAPOKHOZ SÚLYOK BEÁLLTÁSA
                        if i + 1 <= time[-1]:
                            if nevek_nappalos_tmp[e][i + 1] in all_set:
                                pass
                            else:
                                nevek_nappalos_tmp[e][i + 1] = WEIGHT1
                        if i + 2 < time[-1]:
                            if nevek_nappalos_tmp[e][i + 2] in all_set:
                                pass
                            elif nevek_nappalos_tmp[e][i + 2] == WEIGHT1:
                                pass
                            else:
                                nevek_nappalos_tmp[e][i + 2] = WEIGHT2
                        ### ### ELLENŐRZÉS, HOGY ELÉG NAPOT KAPOTT-E
                        if nevek_nappalos_tmp[e][2] == 0:
                            for l in time:
                                if nevek_nappalos_tmp[e][l] <= 1:
                                    nevek_nappalos_tmp[e][l] = 0
                if e == -1:
                    if g < GEN_MAX or nice_fin == 0:
                        continue
            if g < GEN_MAX or nice_fin == 0:
                h_fin = check_nappalos_prog(nevek_nappalos_tmp,d,not_nappalos)
            else:
                h_fin = 1
        else:
            h_fin = h
        if h_fin == 1:
            nice_fin = 1
            if e != -1:
                ### ### NEM KIOSZTOTT NAPOK NULLÁZÁSA
                for i in time:
                    for j in range(len(nevek_tmp)):
                        if nevek_tmp[j][i] <= 1:
                            nevek_tmp[j][i] = 0
                        if nevek_nappalos_tmp[j][i] <= 1:
                            nevek_nappalos_tmp[j][i] = 0
                ### ### TÁBLÁZAT MÁSOLÁS
                nevek = c.deepcopy(nevek_tmp)
                if IFNAPPALOS == 1:
                    nevek_nappalos = c.deepcopy(nevek_nappalos_tmp)
                ### ### SZOLGÁLATI NAPOK ÖSSZESZÁMOLÁSA
                for j in range(len(nevek)):
                    nevek[j][1] = 0
                    if IFNAPPALOS == 1:
                        nevek_nappalos[j][2] = 0
                for j in range(len(nevek)):
                    for i in time:
                        if nevek[j][i] == 6:
                            nevek[j][1] += 1
                        elif nevek[j][i] == 7:
                            nevek[j][1] += 1
                        elif nevek[j][i] == 8:
                            nevek[j][1] += 1
                        if IFNAPPALOS == 1:
                            if nevek_nappalos[j][i] == 9:
                                nevek_nappalos[j][2] += 1
                ### ### LEGJOBB KERESÉSE
                ### ### ÖSSZEMÁSOLÁS nevek -BE
                if IFNAPPALOS == 1:
                    for i in time:
                        for j in range(len(nevek)):
                            if nevek_nappalos[j][i] > 1:
                                nevek[j][i] = nevek_nappalos[j][i]
                    for j in range(len(nevek)):
                        nevek[j][2] = nevek_nappalos[j][2]
                nice_tmp = niceness(nevek, d)
                if nice_tmp > nice:
                    nice = nice_tmp
                    nevek_nice = c.deepcopy(nevek)
            if g < GEN_MAX or nice_fin == 0:
                h_fin = 0
                ### ### TÁBLÁZAT MÁSOLÁS
                nevek = c.deepcopy(wish)
                if IFNAPPALOS == 1:
                    nevek_nappalos = c.deepcopy(wish_nappalos)
                continue
            ### ### KI AKARJUK RAJZOLTATNI A 24-ES ÉS NAPPALOS MŰSZAKOKAT KÜLÖN
                # MIVEL SOK GENERÁLÁS TÖRTÉNT AZÓTA, EZÉRT nevek_nice -T KELL SZÉTSZEDNI
            for i in time:
                for j in range(len(nevek_nice)):
                    if nevek_nice[j][i] > 1 and nevek_nice[j][i] != 9:
                        nevek[j][i] = nevek_nice[j][i]
                    else:
                        nevek[j][i] = 0
                    if IFNAPPALOS == 1:
                        if nevek_nice[j][i] == 9:
                            nevek_nappalos[j][i] = nevek_nice[j][i]
                        else:
                            nevek_nappalos[j][i] = 0
            print('')
            if IFNAPPALOS == 1:
                print('Csak a 24-es kocsik műszakjai:')
            niceprint(nevek, d, 3, 0)
            compare(nevek, wish, d)
            if IFNAPPALOS == 1:
                print('\nCsak a nappalos kocsi műszakjai:')
                niceprint(nevek_nappalos, d, 3, 1)
                compare(nevek_nappalos, wish_nappalos, d)
                print('\nÖsszesített:')
                niceprint(nevek_nice, d, 3, 2)
            ### ### HA NINCS NAPPALOS AKKOR nevek_nice MEGEGYEZIK A nevek-KEL
            check(nevek_nice, d, not_nappalos, IFNAPPALOS)
            print('Generálások száma:', g)
            print('Niceness:', nice)
            print('\nSzeretne újat generálni, elmenteni vagy OMSZ-os táblázatnak megfelelő kirajzoltatást?')
            s = ''
            s = str(input('i/n/m/k: '))
            while s != 'n' and s != 'N':
                if s == 'i' or s == 'I':
                    g = 0
                    nice = -100000
                    h_fin = 0
                    s = 'n'
                    nevek = c.deepcopy(wish)
                    if IFNAPPALOS == 1:
                        nevek_nappalos = c.deepcopy(wish_nappalos)
                    print('\nGenerálás:', '.' * 10, end='')
                    sys.stdout.flush()
                elif s == 'm' or s == 'M':
                    save += 1
                    save_str = 'beosztas' + str(save)
                    if IFSAVE == 0:
                        print('\nAz eddig elmentett beosztások a \'Generalt beosztasok\' \
nevű fileban el fognak veszni. Biztos, hogy folytatja?')
                        s = input('i/n: ')
                        a = 0
                        if s == 'i' or s == 'I':
                            a = 1
                        if s == 'n' or s == 'N':
                            a = 1
                        while a != 1:
                            s = input('i/n: ')
                            if s == 'i' or s == 'I':
                                a = 1
                            if s == 'n' or s == 'N':
                                a = 1
                        if s == 'i' or s == 'I':
                            workbook = xlsxwriter.Workbook('Generalt beosztasok.xlsx')
                            IFSAVE = 1
                        else:
                            s = ''
                            save -= 1
                            print('\nSzeretne újat generálni, elmenteni vagy OMSZ-os táblázatnak \
megfelelő kirajzoltatást?')
                            continue
                    worksheet = workbook.add_worksheet(save_str)
                    row = 1
                    column = 0
                    # NAPOK SORÁNAK KIÍRATÁSA
                    for i in range(d):
                        worksheet.write(row - 1, column + i + 1, i + 1)
                    for j in range(len(nevek_nice)):
                        worksheet.write(row + 2 * j, column, nevek_nice[j][0])
                        for i in time:
                            if nevek_nice[j][i] == 0:
                                worksheet.write(row + 2 * j, column + i - p, None)
                            elif nevek_nice[j][i] == 6:
                                worksheet.write(row + 2 * j, column + i - p, 7)
                            elif nevek_nice[j][i] == 7:
                                worksheet.write(row + 2 * j, column + i - p, 7)
                            elif nevek_nice[j][i] == 8:
                                worksheet.write(row + 2 * j, column + i - p, 8)
                            elif nevek_nice[j][i] == 9:
                                worksheet.write(row + 2 * j, column + i - p, '7n')
                            else:
                                worksheet.write(row + 2 * j, column + i - p, None)
                        for i in time:
                            if nevek_nice[j][i] == 0:
                                if i > time[0]:
                                    if nevek_nice[j][i - 1] == 6:
                                        worksheet.write(row + 2 * j + 1, column + i - p, 7)
                                    elif nevek_nice[j][i - 1] == 7:
                                        worksheet.write(row + 2 * j + 1, column + i - p, 7)
                                    elif nevek_nice[j][i - 1] == 8:
                                        worksheet.write(row + 2 * j + 1, column + i - p, 8)
                                    else:
                                        worksheet.write(row + 2 * j + 1, column + i - p, None)
                                else:
                                    worksheet.write(row + 2 * j + 1, column + i - p, None)
                            elif nevek_nice[j][i] == 6:
                                worksheet.write(row + 2 * j + 1, column + i - p, 'e')
                            elif nevek_nice[j][i] == 7:
                                worksheet.write(row + 2 * j + 1, column + i - p, 'p')
                            elif nevek_nice[j][i] == 8:
                                worksheet.write(row + 2 * j + 1, column + i - p, None)
                            elif nevek_nice[j][i] == 9:
                                worksheet.write(row + 2 * j + 1, column + i - p, 19)
                            else:
                                worksheet.write(row + 2 * j + 1, column + i - p, None)
                    print('\nA mentés véglegesítéséhez miután nem kér több generálást az \'n\' beadásával lépjen ki.')
                    print('Szeretne újat generálni, elmenteni vagy OMSZ-os táblázatnak megfelelő kirajzoltatást?')
                    s = ''
                elif s == 'k' or s == 'K':
                    niceprint(nevek_nice,d,4,2)
                    print('Szeretne újat generálni, elmenteni vagy OMSZ-os táblázatnak megfelelő kirajzoltatást?')
                    s = ''
                else:
                    s = str(input('i/n/m/k: '))

    ### ### ### MENTÉS VÉGLEGESÍTÉSE
    if IFSAVE == 1:
        OK = 0
        while OK == 0:
            try:
                workbook.close()
                OK = 1
                print('\nSikeres mentés.')
            except:
                input('A mentés véglegesítéséhez zárja be a hozzá tartozó excell filet!')
    input('\nSalut.')

main()