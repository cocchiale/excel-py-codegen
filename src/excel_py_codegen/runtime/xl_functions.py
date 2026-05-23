# def range_vals(sheet, range_reference, workbook):
#     """
#     Extracts a range of values from the Excel workbook.
#     Args:
#         sheet (str): Name of the sheet containing the range.
#         range_reference (str): The range reference (e.g., 'A1:B10').
#         workbook (dict): Dictionary of sheet data.
#     Returns:
#         list: A 2D list containing the values in the specified range.
#     """
#     start, end = range_reference.split(':')
#     start_col, start_row = ord(start[0].upper()) - 65, int(start[1:]) - 1
#     end_col, end_row = ord(end[0].upper()) - 65, int(end[1:]) - 1
#     result = []
#     for r in range(start_row, end_row + 1):
#         row = []
#         for c in range(start_col, end_col + 1):
#             cell = chr(65 + c) + str(r + 1)
#             row.append(workbook[sheet].get(cell, None))
#         result.append(row)
#     return result

def xl_sum(*args):
    """
    Simula la funzione SUM di Excel.
    Somma solo i valori numerici, ignorando celle vuote e valori non numerici.
    """
    total = 0
    for arg in args:
        if isinstance(arg, (int, float)):
            total += arg
        elif isinstance(arg, (list, tuple)):
            total += xl_sum(*arg)  # Ricorsione per sommare valori in liste o tuple
        else:
            # Ignora valori non numerici come farebbe Excel
            pass
    return total

def xl_average(*args):
    """
    Simula la funzione AVERAGE di Excel.
    Calcola la media dei valori numerici, ignorando celle vuote e valori non numerici.
    """
    values = _numeric_values(args)
    return (sum(values) / len(values)) if values else None  # Excel restituisce errore se non ci sono numeri

def xl_if(condition, true_val, false_val=""):
    """
    Simula la funzione IF di Excel.
    Restituisce true_val se condition è vera, altrimenti false_val.
    """
    try:
        return true_val if condition else false_val
    except Exception:
        return false_val  # Gestione errori implicita

def xl_iferror(value, fallback):
    """
    Simula la funzione IFERROR di Excel.
    Restituisce il valore se non genera errore, altrimenti restituisce il fallback.
    """
    try:
        return value() if callable(value) else value
    except Exception:
        return fallback() if callable(fallback) else fallback

def xl_max(*args):
    """
    Simula la funzione MAX di Excel.
    Restituisce il valore massimo tra quelli forniti, ignorando celle vuote e valori non numerici.
    """
    values = _numeric_values(args)
    return max(values) if values else None  # Excel restituisce errore se non ci sono numeri

def xl_min(*args):
    """
    Simula la funzione MIN di Excel.
    Restituisce il valore minimo tra quelli forniti, ignorando celle vuote e valori non numerici.
    """
    values = _numeric_values(args)
    return min(values) if values else None  # Excel restituisce errore se non ci sono numeri


def _numeric_values(values):
    result = []
    for value in values:
        if isinstance(value, (int, float)):
            result.append(value)
        elif isinstance(value, (list, tuple)):
            result.extend(_numeric_values(value))
    return result

def xl_count(*args):
    """
    Simula la funzione COUNT di Excel.
    Conta il numero di valori numerici forniti, ignorando celle vuote e valori non numerici.
    """
    count = 0
    for arg in args:
        if isinstance(arg, (int, float)):
            count += 1
        elif isinstance(arg, (list, tuple)):
            count += xl_count(*arg)
    return count

def xl_len(value):
    """
    Simula la funzione LEN di Excel.
    Restituisce la lunghezza di una stringa o del valore convertito in stringa.
    """
    return len(str(value))

def xl_concat(*args):
    """
    Simula la funzione CONCAT di Excel.
    Concatena tutti i valori forniti in una singola stringa.
    Supporta input multipli, inclusi elenchi e tuple nidificati.
    """
    result = []

    def flatten_and_collect(values):
        for val in values:
            if isinstance(val, (list, tuple)):
                flatten_and_collect(val)
            elif val is not None:
                result.append(str(val))
            else:
                result.append('')  # Excel tratta i valori vuoti come stringa vuota

    flatten_and_collect(args)
    return ''.join(result)

def xl_concatenate(*args):
    """
    Simula la funzione CONCATENATE di Excel.
    Concatena tutti i valori forniti come stringhe.
    """
    return ''.join(map(str, args))

def xl_left(text, num_chars):
    """
    Simula la funzione LEFT di Excel.
    Restituisce i primi num_chars caratteri di una stringa.
    Se num_chars è maggiore della lunghezza della stringa, restituisce l'intera stringa.
    """
    text = str(text)
    return text[:num_chars]

def xl_right(text, num_chars):
    """
    Simula la funzione RIGHT di Excel.
    Restituisce gli ultimi num_chars caratteri di una stringa.
    Se num_chars è maggiore della lunghezza della stringa, restituisce l'intera stringa.
    """
    text = str(text)
    return text[-num_chars:]

def xl_mid(text, start_num, num_chars):
    """
    Simula la funzione MID di Excel.
    Restituisce num_chars caratteri di una stringa a partire dalla posizione start_num.
    """
    text = str(text)
    start_index = start_num - 1  # Excel usa un indice 1-based
    return text[start_index:start_index + num_chars]

def xl_vlookup(lookup_value, table, col_index, exact_match=True):
    """
    Simula la funzione VLOOKUP di Excel.
    Cerca un valore nella prima colonna di una tabella e restituisce il valore nella colonna specificata.
    """
    try:
        for row in table:
            if exact_match and row[0] == lookup_value:
                return row[col_index - 1]
            elif not exact_match and lookup_value in str(row[0]):
                return row[col_index - 1]
        return None  # Simula il #N/A di Excel
    except IndexError:
        return None  # Gestione di errori di indice

def xl_hlookup(lookup_value, table, row_index, exact_match=True):
    """
    Simula la funzione HLOOKUP di Excel.
    Cerca un valore nella prima riga di una tabella e restituisce il valore nella riga specificata.
    """
    try:
        if len(table) > 0:
            for i, val in enumerate(table[0]):
                if exact_match and val == lookup_value:
                    return table[row_index - 1][i]
                elif not exact_match and lookup_value in str(val):
                    return table[row_index - 1][i]
        return None  # Simula il #N/A di Excel
    except IndexError:
        return None  # Gestione di errori di indice

# math
import math
from datetime import datetime, date

def xl_round(value, num_digits=0):
    """
    Simula la funzione ROUND di Excel.
    Arrotonda un numero al numero specificato di cifre decimali.
    """
    factor = 10 ** num_digits
    return round(value * factor) / factor

def xl_roundup(value, num_digits=0):
    """
    Simula la funzione ROUNDUP di Excel.
    Arrotonda un numero per eccesso al numero specificato di cifre decimali.
    """
    factor = 10 ** num_digits
    if value >= 0:
        return math.ceil(value * factor) / factor
    else:
        return math.floor(value * factor) / factor

def xl_rounddown(value, num_digits=0):
    """
    Simula la funzione ROUNDDOWN di Excel.
    Arrotonda un numero per difetto al numero specificato di cifre decimali.
    """
    factor = 10 ** num_digits
    if value >= 0:
        return math.floor(value * factor) / factor
    else:
        return math.ceil(value * factor) / factor

def xl_trunc(value, num_digits=0):
    """
    Simula la funzione TRUNC di Excel.
    Tronca un numero al numero specificato di cifre decimali senza arrotondare.
    """
    factor = 10 ** num_digits
    if value >= 0:
        return math.floor(value * factor) / factor
    else:
        return math.ceil(value * factor) / factor

def xl_mod(dividend, divisor):
    """
    Simula la funzione MOD di Excel.
    Restituisce il resto della divisione tra dividend e divisor.
    """
    if divisor == 0:
        return None  # Simula l'errore #DIV/0! di Excel
    return dividend % divisor

def xl_power(base, exponent):
    """
    Simula la funzione POWER di Excel.
    Restituisce il risultato di base elevato a exponent.
    """
    return base ** exponent

def xl_sqrt(value):
    """
    Simula la funzione SQRT di Excel.
    Restituisce la radice quadrata di un numero.
    """
    if value < 0:
        return None  # Simula l'errore di Excel per numeri negativi
    return math.sqrt(value)

# logic 
def xl_and(*args):
    """
    Simula la funzione AND di Excel.
    Restituisce TRUE se tutti gli argomenti sono veri.
    """
    return all(args)

def xl_or(*args):
    """
    Simula la funzione OR di Excel.
    Restituisce TRUE se almeno uno degli argomenti è vero.
    """
    return any(args)

def xl_not(value):
    """
    Simula la funzione NOT di Excel.
    Restituisce il valore opposto (TRUE diventa FALSE e viceversa).
    """
    return not value

# conditional
def xl_countif(range_, criteria):
    """
    Simula la funzione COUNTIF di Excel.
    Conta il numero di celle in un intervallo che soddisfano un criterio.
    """
    count = 0
    for value in range_:
        if value == criteria:
            count += 1
    return count

def xl_sumif(range_, criteria, sum_range=None):
    """
    Simula la funzione SUMIF di Excel.
    Somma i valori che soddisfano un criterio.
    """
    if sum_range is None:
        sum_range = range_
    total = 0
    for value, sum_value in zip(range_, sum_range):
        if value == criteria:
            total += sum_value
    return total

# date
def xl_now():
    """
    Simula la funzione NOW di Excel.
    Restituisce la data e l'ora corrente.
    """
    return datetime.now()

def xl_today():
    """
    Simula la funzione TODAY di Excel.
    Restituisce la data corrente senza l'ora.
    """
    return date.today()

def xl_edate(start_date, months):
    """
    Simula la funzione EDATE di Excel.
    
    Args:
        start_date (datetime.date): Data di partenza.
        months (int): Numero di mesi da aggiungere (può essere negativo).
    
    Returns:
        datetime.date: La nuova data con i mesi aggiunti.
    """
    if not isinstance(start_date, date):
        return None  # Excel restituisce errore se la data è invalida

    year = start_date.year + ((start_date.month - 1 + months) // 12)
    month = (start_date.month - 1 + months) % 12 + 1
    day = start_date.day

    # Gestione dei mesi con meno giorni
    try:
        return date(year, month, day)
    except ValueError:
        # Se il giorno non esiste (es. 31 febbraio), torna all'ultimo giorno del mese
        from calendar import monthrange
        last_day = monthrange(year, month)[1]
        return date(year, month, last_day)

# text
def xl_text(value, format_string):
    """
    Simula la funzione TEXT di Excel.
    Restituisce il valore formattato come stringa secondo il formato specificato.
    """
    try:
        return format(value, format_string)
    except Exception:
        return None  # Simula l'errore di Excel in caso di formato non valido

def xl_find(substring, text, start=1):
    """
    Simula la funzione FIND di Excel.
    Restituisce la posizione della prima occorrenza di una sottostringa in una stringa.
    """
    index = text.find(substring, start - 1)
    return index + 1 if index != -1 else None  # Excel restituisce errore se non trovato

def xl_search(substring, text, start=1):
    """
    Simula la funzione SEARCH di Excel.
    Restituisce la posizione della prima occorrenza di una sottostringa in una stringa (case insensitive).
    """
    index = text.lower().find(substring.lower(), start - 1)
    return index + 1 if index != -1 else None  # Excel restituisce errore se non trovato

def xl_replace(text, start, num_chars, new_text):
    """
    Simula la funzione REPLACE di Excel.
    Sostituisce una parte di una stringa con un nuovo testo.
    """
    return text[:start - 1] + new_text + text[start - 1 + num_chars:]

def xl_substitute(text, old_text, new_text):
    """
    Simula la funzione SUBSTITUTE di Excel.
    Sostituisce tutte le occorrenze di una sottostringa con un nuovo testo.
    """
    return text.replace(old_text, new_text)

def xl_proper(text):
    """
    Simula la funzione PROPER di Excel.
    Converte il primo carattere di ogni parola in maiuscolo.
    """
    return text.title()

def xl_upper(text):
    """
    Simula la funzione UPPER di Excel.
    Converte tutto il testo in maiuscolo.
    """
    return text.upper()

def xl_lower(text):
    """
    Simula la funzione LOWER di Excel.
    Converte tutto il testo in minuscolo.
    """
    return text.lower()

# info
def xl_iserror(value):
    """
    Simula la funzione ISERROR di Excel.
    Restituisce TRUE se il valore è un errore.
    """
    return value is None

def xl_isnumber(value):
    """
    Simula la funzione ISNUMBER di Excel.
    Restituisce TRUE se il valore è numerico.
    """
    return isinstance(value, (int, float))

def xl_isblank(value):
    """
    Simula la funzione ISBLANK di Excel.
    Restituisce TRUE se il valore è vuoto (None).
    """
    return value is None

# search
def xl_match(lookup_value, lookup_array):
    """
    Simula la funzione MATCH di Excel.
    Restituisce la posizione di un valore in un array.
    """
    try:
        return lookup_array.index(lookup_value) + 1
    except ValueError:
        return None  # Simula l'errore #N/A di Excel

def xl_index(array, row_num, col_num=1):
    """
    Simula la funzione INDEX di Excel.
    Restituisce il valore in una cella specificata da row_num e col_num.
    """
    try:
        return array[row_num - 1][col_num - 1]
    except IndexError:
        return None  # Simula l'errore di Excel se l'indice è fuori limite

def xl_rank(number, ref, order=0):
    """
    Simula la funzione Excel RANK.
    
    :param number: Il numero di cui calcolare il rango.
    :param ref: Lista di numeri (riferimento intervallo).
    :param order: Se 0 (default), calcola in ordine decrescente, se 1 calcola in ordine crescente.
    :return: Il rango del numero nell'intervallo.
    """
    # Ordinamento dell'intervallo in base all'ordine richiesto
    if order == 0:
        sorted_ref = sorted(ref, reverse=True)  # Decrescente
    else:
        sorted_ref = sorted(ref)  # Crescente

    # Trova la posizione del 'number' nell'intervallo ordinato
    rank = sorted_ref.index(number) + 1  # Indice + 1 per il rango (parte da 1)

    return rank
