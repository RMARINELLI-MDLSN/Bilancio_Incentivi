"""Interfaccia Tkinter ispirata al riferimento fornito.

Avvio: python interfaccia_bilancio.py
Richiede Python 3 con Tkinter (su Ubuntu/Debian: python3-tk).
Dipendenza: pip install openpyxl
Template e file delle mappature si configurano in config.json accanto allo script.
Le mappature sono contenute separatamente in mappature.json.
I percorsi relativi sono risolti rispetto alla cartella del file config.json.
I menu sono editabili. Province, comuni, CAP e ATECO possono essere
popolati collegando i propri elenchi tramite ELENCHI.
"""

import json
import os
import re
import tempfile
from string import Formatter
from datetime import datetime
import math
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_to_tuple
from openpyxl.cell.cell import MergedCell


REGIONI = (
    "Abruzzo", "Basilicata", "Calabria", "Campania", "Emilia-Romagna",
    "Friuli-Venezia Giulia", "Lazio", "Liguria", "Lombardia", "Marche",
    "Molise", "Piemonte", "Puglia", "Sardegna", "Sicilia", "Toscana",
    "Trentino-Alto Adige", "Umbria", "Valle d'Aosta", "Veneto",
)
ELENCHI = {"regione": REGIONI, "provincia": (), "comune": (), "cap": (), "ateco": ()}


CAMPI_INTERFACCIA = {
    "ragione_sociale", "forma_giuridica", "codice_fiscale", "partita_iva",
    "occupati_ula", "ateco_prevalente", "ateco_secondario",
} | {f"{unita}_{campo}" for unita in ("unita_produttiva", "unita_secondaria")
     for campo in ("regione", "provincia", "cap", "comune", "indirizzo")}


def nome_esportazione(ragione_sociale, formato_nome_file, formato_data, istante=None):
    """Applica il formato configurato usando la data e ora locali."""
    if not isinstance(formato_nome_file, str) or not formato_nome_file.endswith(".xlsx"):
        raise ValueError("formato_nome_file deve essere una stringa che termina con .xlsx.")
    if not isinstance(formato_data, str) or not formato_data:
        raise ValueError("formato_data deve essere una stringa non vuota.")
    try:
        for _, campo, specifica, conversione in Formatter().parse(formato_nome_file):
            if campo is not None and (campo not in {"ragione_sociale", "data_esportazione"}
                                      or specifica or conversione):
                raise ValueError("Usa soltanto {ragione_sociale} e {data_esportazione} nel formato del nome.")
        ragione = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", ragione_sociale).strip(" .")[:120]
        data = (istante or datetime.now()).strftime(formato_data)
        nome = formato_nome_file.format(ragione_sociale=ragione, data_esportazione=data)
    except (ValueError, KeyError) as errore:
        raise ValueError(f"Formato del nome file non valido: {errore}") from errore
    # Se la ragione sociale manca, elimina il separatore vuoto del formato base.
    if not ragione:
        nome = re.sub(r"_{2,}", "_", nome)
    nome = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", nome).strip(" .")
    if not nome.endswith(".xlsx") or not nome[:-5].strip(" ."):
        raise ValueError("Il formato configurato genera un nome file vuoto o non valido.")
    if len(nome.encode("utf-8")) > 240:
        raise ValueError("Il nome generato è troppo lungo: abbrevia il formato o la ragione sociale.")
    return nome


def carica_config(percorso=None):
    percorso = Path(percorso) if percorso else Path(__file__).with_name("config.json")
    try:
        config = json.loads(percorso.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as errore:
        raise ValueError(f"Impossibile leggere {percorso}: {errore}") from errore
    if not isinstance(config, dict):
        raise ValueError("config.json deve contenere un oggetto JSON.")
    template = config.get("template_output")
    if not isinstance(template, str) or not template.strip():
        raise ValueError("Configura template_output con il nome o percorso del template.")
    template = Path(template).expanduser()
    if not template.is_absolute():
        template = percorso.resolve().parent / template
    if template.suffix.lower() != ".xlsx" or not template.is_file():
        raise ValueError(f"Template .xlsx non trovato: {template}")
    file_mappature = config.get("file_mappature")
    if not isinstance(file_mappature, str) or not file_mappature.strip():
        raise ValueError("Configura file_mappature con il nome o percorso del file JSON.")
    file_mappature = Path(file_mappature).expanduser()
    if not file_mappature.is_absolute():
        file_mappature = percorso.resolve().parent / file_mappature
    try:
        mappature = json.loads(file_mappature.read_text(encoding="utf-8-sig"))
    except (OSError, ValueError) as errore:
        raise ValueError(f"Impossibile leggere le mappature da {file_mappature}: {errore}") from errore
    if not isinstance(mappature, list) or not mappature:
        raise ValueError("mappature deve essere una lista con almeno una mappatura.")
    destinazioni = set()
    for i, mappa in enumerate(mappature, 1):
        if not isinstance(mappa, dict):
            raise ValueError(f"Mappatura {i}: deve essere un oggetto JSON.")
        for lato in ("origine", "destinazione"):
            campo = mappa.get(lato)
            if not isinstance(campo, dict):
                raise ValueError(f"Mappatura {i}: manca {lato}.")
            if "campo_interfaccia" in campo:
                if (set(campo) != {"campo_interfaccia"} or not isinstance(campo["campo_interfaccia"], str)
                        or campo["campo_interfaccia"] not in CAMPI_INTERFACCIA):
                    raise ValueError(f'Mappatura {i}: campo interfaccia non valido: {campo.get("campo_interfaccia")!r}.')
                continue
            if not isinstance(campo.get("foglio"), str) or not campo["foglio"].strip():
                raise ValueError(f"Mappatura {i}: foglio {lato} non valido.")
            cella = campo.get("cella")
            if not isinstance(cella, str) or not re.fullmatch(r"[A-Za-z]{1,3}[1-9][0-9]{0,6}", cella):
                raise ValueError(f"Mappatura {i}: cella {lato} non valida; usa ad esempio C3.")
            riga, colonna = coordinate_to_tuple(cella)
            if riga > 1048576 or colonna > 16384:
                raise ValueError(f"Mappatura {i}: cella oltre i limiti Excel.")
            campo["cella"] = cella.upper()
            campo["foglio"] = campo["foglio"].strip()
        dest = mappa["destinazione"]
        chiave = (("interfaccia", dest["campo_interfaccia"]) if "campo_interfaccia" in dest
                  else ("excel", dest["foglio"].casefold(), dest["cella"]))
        if chiave in destinazioni:
            raise ValueError(f"Mappatura {i}: destinazione duplicata {chiave}.")
        destinazioni.add(chiave)
    formato_nome = config.get("formato_nome_file")
    formato_data = config.get("formato_data")
    nome_esportazione("", formato_nome, formato_data)
    return template, mappature, {"formato_nome_file": formato_nome, "formato_data": formato_data}


def trova_foglio(libro, nome):
    for foglio in libro:
        if foglio.title.strip().casefold() == nome.strip().casefold():
            return foglio
    raise ValueError(f'Foglio "{nome}" non trovato. Disponibili: {", ".join(libro.sheetnames)}')


def leggi_mappature(bilancio, mappature, campi=None):
    """Risolve Excel e campi UI per dipendenze, indipendentemente dall'ordine.

    I campi con una mappatura in ingresso assumono il valore importato.
    Gli altri campi conservano il valore digitato. Nessun widget viene
    modificato finché tutte le mappature non sono risolte correttamente.
    """
    campi = campi or {}
    iniziali = {nome: valore.get() if hasattr(valore, "get") else valore
                for nome, valore in campi.items()}
    produttori = {m["destinazione"]["campo_interfaccia"]: i
                  for i, m in enumerate(mappature) if "campo_interfaccia" in m["destinazione"]}
    libri = []
    risolti = {}
    in_corso = set()
    sorgente = formule = None
    try:
        if any("foglio" in m["origine"] for m in mappature):
            percorso = Path(bilancio)
            if not percorso.is_file() or percorso.suffix.lower() != ".xlsx":
                raise ValueError("Seleziona un file Bilancio Excel in formato .xlsx.")
            sorgente = load_workbook(percorso, data_only=True)
            libri.append(sorgente)
            formule = load_workbook(percorso, data_only=False)
            libri.append(formule)

        def risolvi(indice):
            if indice in risolti:
                return risolti[indice]
            if indice in in_corso:
                raise ValueError("Le mappature contengono un ciclo tra campi dell’interfaccia.")
            in_corso.add(indice)
            origine = mappature[indice]["origine"]
            if "campo_interfaccia" in origine:
                nome = origine["campo_interfaccia"]
                if nome in produttori:
                    valore = risolvi(produttori[nome])
                    valore = "" if valore is None else str(valore)
                elif nome in iniziali:
                    valore = iniziali[nome]
                else:
                    raise ValueError(f"Valore del campo interfaccia non disponibile: {nome}.")
            else:
                valore = trova_foglio(sorgente, origine["foglio"])[origine["cella"]].value
                if valore is None:
                    originale = trova_foglio(formule, origine["foglio"])[origine["cella"]]
                    if originale.data_type == "f":
                        riferimento = f'{origine["foglio"]}!{origine["cella"]}'
                        raise ValueError(f"{riferimento}: formula senza risultato salvato. "
                                         "Apri il Bilancio in Excel, ricalcola, salva e riprova.")
            risolti[indice] = valore
            in_corso.remove(indice)
            return valore

        return [risolvi(i) for i in range(len(mappature))]
    finally:
        for libro in libri:
            libro.close()


def aggiorna_campi_interfaccia(campi, mappature, valori):
    for mappa, valore in zip(mappature, valori):
        campo = mappa["destinazione"].get("campo_interfaccia")
        if campo:
            campi[campo].set("" if valore is None else str(valore))


def esporta_excel(bilancio, template, destinazione, mappature, valori=None):
    """Copia i valori configurati preservando gli altri contenuti del template."""
    bilancio, template, destinazione = map(Path, (bilancio, template, destinazione))
    if destinazione.resolve() in (bilancio.resolve(), template.resolve()):
        raise ValueError("Il file generato deve essere diverso da Bilancio e template.")
    if valori is None:
        valori = leggi_mappature(bilancio, mappature)
    if len(valori) != len(mappature):
        raise ValueError("Il numero di valori non corrisponde alle mappature.")
    libro = load_workbook(template)
    temporaneo = None
    vuote = []
    try:
        for mappa, valore in zip(mappature, valori):
            origine, dest = mappa["origine"], mappa["destinazione"]
            if "campo_interfaccia" in dest:
                continue
            if valore is None or valore == "":
                riferimento = (origine["campo_interfaccia"] if "campo_interfaccia" in origine
                               else f'{origine["foglio"]}!{origine["cella"]}')
                if riferimento not in vuote:
                    vuote.append(riferimento)
            cella = trova_foglio(libro, dest["foglio"])[dest["cella"]]
            if isinstance(cella, MergedCell):
                raise ValueError(f'{dest["foglio"]}!{dest["cella"]}: usa la prima cella dell’area unita.')
            cella.value = valore
            if isinstance(valore, str):
                cella.data_type = "s"
        with tempfile.NamedTemporaryFile(dir=destinazione.parent, suffix=".xlsx", delete=False) as f:
            temporaneo = Path(f.name)
        libro.save(temporaneo)
        os.replace(temporaneo, destinazione)
    finally:
        libro.close()
        if temporaneo is not None:
            temporaneo.unlink(missing_ok=True)
    return vuote


class BilancioApp(tk.Tk):
    GRIGIO = "#d9d9d9"
    VERDE = "#daf2d0"
    AZZURRO = "#dae9f8"

    def __init__(self):
        super().__init__()
        self.title("Tool Bilancio Mendelsohn")
        self.geometry("920x646")
        self.resizable(False, False)
        self.configure(bg=self.GRIGIO)
        self.option_add("*Font", ("Arial", 10))
        self.campi = {}
        self.sorgenti = {nome: tk.StringVar(self) for nome in ("bilancio", "elenco_trasparenza")}
        stile = ttk.Style(self)
        stile.theme_use("clam")
        stile.configure("Modulo.TCombobox", fieldbackground="white", background="white",
                        borderwidth=0, arrowsize=12, padding=0)
        stile.map("Modulo.TCombobox", fieldbackground=[("readonly", "white")])

        bordo = tk.Frame(self, bg=self.GRIGIO, highlightbackground="black", highlightthickness=2)
        bordo.place(x=0, y=0, relwidth=1, relheight=1)
        self.etichetta(bordo, "Tool Bilancio Mendelsohn", 103, 17, grassetto=True)
        self.etichetta(bordo, "Rev. 1.0", 772, 17)

        sorgenti = self.pannello(bordo, 50, 47, 817, 133, self.VERDE)
        self.etichetta(sorgenti, "File sorgente", 2, 1, grassetto=True)
        self.riga_file(sorgenti, "Bilancio", "bilancio", 31)
        self.riga_file(sorgenti, "Elenco trasparenza", "elenco_trasparenza", 81)

        dati = self.pannello(bordo, 50, 195, 817, 401, self.AZZURRO)
        self.etichetta(dati, "Dati cliente", 2, 1, grassetto=True)
        self.campo(dati, "Ragione sociale", "ragione_sociale", 50, 33)
        self.campo(dati, "Forma giuridica", "forma_giuridica", 305, 33)
        self.campo(dati, "Codice fiscale", "codice_fiscale", 50, 65)
        self.campo(dati, "Partita IVA", "partita_iva", 305, 65)
        self.campo(dati, "Occupati (ULA)", "occupati_ula", 560, 65)
        self.campo(dati, "Codice ATECO prevalente", "ateco_prevalente", 50, 97,
                   larghezza=459, elenco="ateco")

        self.unita(dati, "Unità produttiva", "unita_produttiva", 143)
        self.unita(dati, "Unità produttiva secondaria", "unita_secondaria", 255)
        self.campo(dati, "Codice ATECO dell’attività interessata (SECONDARIO)",
                   "ateco_secondario", 50, 353, larghezza=459, elenco="ateco")

        self.pulsante(bordo, "Genera File", self.genera_file, 661, 611, 155)

    @staticmethod
    def pannello(parent, x, y, w, h, colore):
        frame = tk.Frame(parent, bg=colore, highlightbackground="black", highlightthickness=1)
        frame.place(x=x, y=y, width=w, height=h)
        return frame

    @staticmethod
    def etichetta(parent, testo, x, y, grassetto=False):
        label = tk.Label(parent, text=testo, bg=parent.cget("bg"), fg="black",
                         font=("Arial", 10, "bold" if grassetto else "normal"),
                         anchor="w", padx=0, pady=0)
        label.place(x=x, y=y, height=16)
        return label

    @staticmethod
    def pulsante(parent, testo, comando, x, y, larghezza):
        button = tk.Button(parent, text=testo, command=comando, bg=parent.cget("bg"),
                           fg="black", activebackground="#c7dec0", relief="solid",
                           bd=1, padx=0, pady=0, cursor="hand2", font=("Arial", 9))
        button.place(x=x, y=y, width=larghezza, height=20)
        return button

    def riga_file(self, parent, titolo, chiave, y):
        box = self.pannello(parent, 50, y, 409, 35, self.VERDE)
        self.etichetta(box, titolo, 2, 0)
        entry = tk.Entry(box, textvariable=self.sorgenti[chiave], relief="flat",
                         readonlybackground="white", state="readonly", bd=0)
        entry.place(x=1, y=16, width=405, height=17)
        self.pulsante(parent, "Seleziona file", lambda: self.seleziona_file(chiave),
                      509, y + 16, 104)

    def campo(self, parent, titolo, chiave, x, y, larghezza=204, elenco=None):
        self.etichetta(parent, titolo, x + 2, y, grassetto=True)
        valore = tk.StringVar(self)
        self.campi[chiave] = valore
        if elenco is not None:
            widget = ttk.Combobox(parent, textvariable=valore, values=ELENCHI[elenco],
                                  style="Modulo.TCombobox", state="normal")
        else:
            widget = tk.Entry(parent, textvariable=valore, relief="flat", bd=0,
                              bg="white", highlightthickness=1,
                              highlightbackground="white", highlightcolor="#218346")
        widget.place(x=x, y=y + 16, width=larghezza, height=18)

    def unita(self, parent, titolo, prefisso, y):
        self.etichetta(parent, titolo, 2, y, grassetto=True)
        for testo, chiave, x, offset in (
            ("Regione", "regione", 50, 32), ("Provincia", "provincia", 305, 32),
            ("CAP", "cap", 50, 64), ("Comune", "comune", 305, 64),
            ("Indirizzo e numero civico", "indirizzo", 560, 64),
        ):
            self.campo(parent, testo, f"{prefisso}_{chiave}", x, y + offset,
                       elenco=chiave if chiave in ELENCHI else None)

    def seleziona_file(self, chiave):
        percorso = filedialog.askopenfilename(
            parent=self, title="Seleziona " + chiave.replace("_", " "),
            filetypes=([("Excel", "*.xlsx")] if chiave == "bilancio" else
                       [("Documenti", "*.xlsx *.xls *.csv *.pdf *.xml"), ("Tutti i file", "*")]))
        if percorso:
            if chiave == "bilancio":
                try:
                    _, mappature, _ = carica_config()
                    # La selezione del Bilancio importa soltanto i campi UI.
                    mappature = [m for m in mappature if "campo_interfaccia" in m["destinazione"]]
                    valori = leggi_mappature(percorso, mappature, self.campi)
                    aggiorna_campi_interfaccia(self.campi, mappature, valori)
                except Exception as errore:
                    messagebox.showerror("Lettura Bilancio non riuscita", str(errore), parent=self)
                    return
            self.sorgenti[chiave].set(percorso)

    def raccogli_dati(self):
        dati = {chiave: valore.get().strip() for chiave, valore in self.campi.items()}
        ula = dati["occupati_ula"]
        if ula:
            try:
                numero = float(ula.replace(",", "."))
                if not math.isfinite(numero) or numero < 0:
                    raise ValueError
            except ValueError:
                raise ValueError("Occupati (ULA): inserisci un numero positivo o zero.") from None
        for chiave, valore in dati.items():
            if chiave.endswith("_cap") and valore and (len(valore) != 5 or not valore.isascii() or not valore.isdigit()):
                raise ValueError("Il CAP deve contenere cinque cifre.")
        return {"file_sorgente": {k: v.get() for k, v in self.sorgenti.items()}, "dati_cliente": dati}

    def genera_file(self):
        bilancio = self.sorgenti["bilancio"].get()
        try:
            # Riletta a ogni clic: non occorre riavviare dopo una modifica.
            template, mappature, formato = carica_config()
            # In esportazione i campi UI sono sorgenti correnti, mai ricaricati.
            # Le mappature dirette Excel -> Excel restano indipendenti dai campi UI.
            mappature = [m for m in mappature if "foglio" in m["destinazione"]]
            if not mappature:
                raise ValueError("Non sono configurate mappature verso il file Excel di output.")
            valori = leggi_mappature(bilancio, mappature, self.campi)
            cartella = filedialog.askdirectory(parent=self, title="Scegli dove salvare il file generato")
            if not cartella:
                return
            percorso = Path(cartella) / nome_esportazione(self.campi["ragione_sociale"].get(), **formato)
            if percorso.exists() and not messagebox.askyesno(
                    "File già presente", f"Sostituire {percorso.name}?", parent=self):
                return
            vuote = esporta_excel(bilancio, template, percorso, mappature, valori)
        except Exception as errore:
            messagebox.showerror("Esportazione non riuscita", str(errore), parent=self)
            return
        messaggio = "File Excel salvato in:\n" + str(percorso)
        if vuote:
            messaggio += "\n\nCelle sorgente vuote (destinazioni svuotate):\n" + "\n".join(vuote)
        messagebox.showinfo("File generato", messaggio, parent=self)


if __name__ == "__main__":
    BilancioApp().mainloop()
