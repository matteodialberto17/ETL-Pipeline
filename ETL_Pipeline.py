import os
import time
import random
import requests
from typing import List, Dict, Any, Optional
import json
import datetime
import re
from pydantic import BaseModel, Field, EmailStr, field_validator, model_validator
import pandas as pd
from openpyxl import load_workbook


##############################################################################################
# L'idea di questa sezione è:
# stabilire una connessione stabile ed autorizzata via TOKEN per estrarre i dati dal DPN
# estrarre tutti i dati pertinenti da DPN leggendo le chiamate JSON dal front-end
##############################################################################################

def create_session() -> requests.Session:
    """
    Creiamo una sessione HTTP persistente e centralizzata. Riduce latenza tramite Connection Pooling
    input - None
    output - sessione HTTP con headers preconfigurati per l'autenticazione e la comunicazione con l'API DPN
    """
    sesh = requests.Session()
    token = os.getenv("DELOITTE_API_TOKEN")  # token va inserito in questa variabile tramite il terminal
    if not token:
        raise ValueError("Token mancante: imposta la variabile d'ambiente DELOITTE_API_TOKEN")
        
    # tutti questi parametri si trovano nella sezione headers delle chiamate JSON quando fai inspect della pagina DPN
    sesh.headers.update({
        "Authorization": f"Bearer {token}",
        "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/149.0.0.0 Safari/537.36",
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "en-GB,en-US;q=0.9,en;q=0.8,it;q=0.7",
        "Origin": "https://people.deloitte",
        "Connection": "keep-alive"
    })
    return sesh


# Adesso che abbiamo una connessione stabile possiamo usarla per estrarre dati su CV e skill
# Questi sono il formato standard degli url di chiamata
skills_url_BASE = "https://apim.people.deloitte/MRS?email={email}"
cv_url_BASE = "https://apim.people.deloitte/personresumes?email={email}"
lingue_url_BASE = "https://apim.people.deloitte/deloitteinformation?email={email}"
add_lingue_url_BASE = "https://apim.people.deloitte/people?email={email}"
askmeabout_url_BASE = "https://apim.people.deloitte/Businesscard?email={email}"


def estrattore_dati(email: str, sessione: requests.Session) -> Optional[Dict[str, Any]]:
    """
    Legge le chiamate JSON dal sito DPN e importa i dati rilevanti.
    Pulisce i dati, estraendo le informazioni necessarie e le colloca in un unico dizionario.
    input - email del dipendente di cui vogliamo estrarre i dati, sessione HTTP creata con create_session()
    output - Un oggetto Dict con le informazioni rilevanti all'analisi, o None in caso di errori di rete o altri problemi durante l'estrazione
    """
    # mette l'email input nell' url BASE per accedere l'info di quel profilo
    skills_url = skills_url_BASE.format(email=email)
    cv_url = cv_url_BASE.format(email=email)
    lingue_url = lingue_url_BASE.format(email=email)
    add_lingue_url = add_lingue_url_BASE.format(email=email)
    askmeabout_url = askmeabout_url_BASE.format(email=email)

    # Inseriamo un try statement per prevenire interruzioni di rete per esempio problemi wifi, scadenza token etc.
    try:
        # estrazione dati grezzi JSON da DPN
        risposta_skills = sessione.get(skills_url, timeout=60)
        risposta_skills.raise_for_status()  # se riceve un 200 code, non fa nulla. Se riceve un 400, lancia un errore HTTP
        skills_data = risposta_skills.json()  # converte JSON in struttura nativa python

        risposta_cv = sessione.get(cv_url, timeout=60)
        risposta_cv.raise_for_status()
        cv_data = risposta_cv.json()

        risposta_info = sessione.get(lingue_url, timeout=60)
        risposta_info.raise_for_status()
        info_data = risposta_info.json()

        risposta_add_lingue = sessione.get(add_lingue_url, timeout=60)
        risposta_add_lingue.raise_for_status()
        add_lingue_data = risposta_add_lingue.json()

        risposta_askmeabout = sessione.get(askmeabout_url, timeout=60)
        risposta_askmeabout.raise_for_status()
        askmeabout_data = risposta_askmeabout.json()

        # unico pacchetto per tutti dati grezzi JSON
        pacchetto_dati = {
            "email": email,
            "personSkills": skills_data,
            "cv_files": cv_data,
            "info": info_data,
            "add_lingue": add_lingue_data,
            "askmeabout": askmeabout_data
        }

        print(f" [+] Dati estratti con successo per: {email}")
        return pacchetto_dati

    # se ci dovessero essere interruzioni, il ramo except del try statement lancia l'errore http
    except requests.exceptions.HTTPError as http_err:
        print(f" [!] Errore di rete HTTP per {email}: {http_err}")
        return None
    except Exception as err:
        print(f"Errore imprevisto durante l'estrazione per {email}: {err}")
        return None


###################################################################################################################
# In questa sezione:
# Creiamo un tipo di oggetto 'skill' e diciamo al computer come estrarlo dal pacchetto_dati grezzo e pulirlo
# Idem per un oggetto 'profile' che conterrà attributi relativi al cv e la lista di skill puliti
###################################################################################################################

### Creiamo delle classi per stabilire la struttura standard di uno 'skill' e di un 'profilo utente DPN'
### Scelta di usare BaseModel al posto di __init__ per una migliore validazione dei dati e type-hinting più chiari.

class Skill(BaseModel):
    """
    La struttura di uno skill tipico che sarà inputtato nelle funzioni di analisi
    """
    skillname: str
    categoria: str
    prof: str
    clusters: List[str] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def pulizia_skill_chain(cls, value: Any) -> Any:
        """
        Questa funzione serve a estrarre gli str che ci interessano dalla lunga lista separata
        da \\ che è il dato grezzo JSON, isolando categoria, sotto-cluster e nome della skill.
        """
        if isinstance(value, dict):
            description = value.get("description", "")
            level = value.get("level") or "Lowest"
            
            separazione_stringa = [part.strip() for part in description.split("\\") if part.strip()]
            
            categoria = separazione_stringa[0] if separazione_stringa else "Unknown"
            skillname = separazione_stringa[-1] if separazione_stringa else "Unknown"
            # I cluster intermedi (o la categoria stessa se non ci sono sotto-livelli)
            clusters = separazione_stringa[1:-1] if len(separazione_stringa) > 2 else [categoria]
            
            return {
                "skillname": skillname,
                "categoria": categoria,
                "prof": level,
                "clusters": clusters
            }
        return value


class Profile(BaseModel):
    """
    La struttura di un profilo tipico DPN validato e pulito
    """
    email: EmailStr
    cv: bool = False
    cv_update: Optional[datetime.date] = None
    # se non ci sono skill non possiamo mettere None pk al calcolo della categoria più forte dobbiamo avere una lista
    skills: List[Skill] = Field(default_factory=list)  # default_factory crea una lista vuota nuova e unica
    info: List[str] = Field(default_factory=list)
    add_lingue: str = ""
    askmeabout: List[str] = Field(default_factory=list)
    certifications: List[str] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def pulizia_profilo(cls, data: Any) -> Any:
        if isinstance(data, dict):
            email = data.get("email")

            # Analisi del CV dal sotto-JSON 'cv_files'
            cv_raw = data.get("cv_files")
            cv_list = cv_raw if isinstance(cv_raw, list) else (cv_raw.get("result", []) if isinstance(cv_raw, dict) else [])
            has_cv = bool(cv_list)
            last_update = None
            if has_cv and isinstance(cv_list[0], dict):
                raw_date = cv_list[0].get("lastModifiedDate") or cv_list[0].get("updatedDate") or ""
                if raw_date and "T" in str(raw_date):
                    last_update = str(raw_date).split("T")[0]

            # Questi blocchi vanno a prendere i pezzi delle chiamate JSON grezze che ci servono dai dizionari nidificati
            skills_data = data.get("personSkills") or {}  # questo personSkills è una chiave nel nostro pacchetto dati
            raw_skills = skills_data.get("personSkills", []) or []  # questo personSkills è la chiave nel dizionario JSON

            info = data.get("info") or {}
            person_dict = info.get("personProfessionalInformation") or {}
            result_info_dict = person_dict.get("result") or {}
            raw_info = result_info_dict.get("languageInfo") or []

            add_lingue = data.get("add_lingue") or {}
            spec_dict = add_lingue.get("Specializationsdetails") or {}
            p_a_i_dict = spec_dict.get("personAdditionalInformation") or {}
            result_add_lang_dict = p_a_i_dict.get("result") or {}
            raw_add_lingue = result_add_lang_dict.get("additionalLanguages") or ""

            askmeabout = data.get("askmeabout") or {}
            person_ama = askmeabout.get("personAskMeAbouts") or {}
            result_askmeabout = person_ama.get("result") or []

            askmeabout_list: List[str] = []
            if isinstance(result_askmeabout, list) and len(result_askmeabout) > 0:
                for tag in result_askmeabout:
                    if isinstance(tag, dict):
                        tagname = tag.get("tag", "").strip().lower()
                        if tagname:
                            askmeabout_list.append(tagname)

            certifications = data.get("certifications") or {}
            person_cert = certifications.get("personCertifications") or {}
            result_certifications = person_cert.get("result") or []

            certifications_list: List[str] = []
            if isinstance(result_certifications, list) and len(result_certifications) > 0:
                for cert in result_certifications:
                    if isinstance(cert, dict):
                        cert_name = cert.get("certification", "").strip().lower()
                        if cert_name:
                            certifications_list.append(cert_name)

            return {
                "email": email,
                "cv": has_cv,
                "cv_update": last_update,
                "skills": raw_skills,  # Passiamo la lista grezza, ci penserà il validatore di Skill a pulirle una ad una
                "info": raw_info if isinstance(raw_info, list) else [],
                "add_lingue": str(raw_add_lingue) if raw_add_lingue else "",
                "askmeabout": askmeabout_list,
                "certifications": certifications_list
            }
        else:
            return data


class SkillEval:
    """
    Classe con metodo per calcolare il cluster di skill in cui un dipendente è più forte basandoci
    sui pesi delle proficiency.
    """
    # I pesi rendono il calcolo del cluster più forte del dipendente tangibile ed aritmetico
    Pesi = {
        "Lowest": 1,
        "Middle": 3,
        "Highest": 5,
    }

    @classmethod
    def cluster_top(cls, skills: List[Skill]) -> dict:
        """
        Questa funzione calcola il cluster in cui un dipendente è più forte grazie ai pesi
        assegnati a ogni proficiency, il numero di skill in ogni categoria e l'elenco delle lingue parlate.
        Grazie al decoratore @classmethod viene iniettata e resa parte strutturale della classe.
        input - La lista di skills (pulita) di un impiegato
        output - Un dizionario con il cluster più forte, il numero di skill in ogni categoria
                 e l'elenco delle lingue parlate
        """
        if not skills:  # una lista vuota ha un valore Bool intrinseco False
            return {
                "cluster_dominante": "Nessuna skill",
                "popolazione_categorie": {},
                "lingue_skills": []
            }

        # questo dizionario conterrà tutti gli output pertinenti agli skill
        cluster_punteggio: Dict[str, int] = {}
        cat_conto: Dict[str, int] = {}
        lingue_skills: List[str] = []

        for skill in skills:
            categoria = skill.categoria
            skillname = skill.skillname
            proficiency = skill.prof
            clusters = skill.clusters

            peso = cls.Pesi.get(skill.prof, 1)  # andiamo a prendere il peso dal dizionario Pesi in base alla prof nella classe skill
            for cluster in clusters:
                cluster_punteggio[cluster] = cluster_punteggio.get(cluster, 0) + peso

            cat_conto[skill.categoria] = cat_conto.get(skill.categoria, 0) + 1  # calcoliamo il numero di skill nella categoria

            if categoria.lower().startswith("language"):  # .lower e .startswith per evitare errori legati a 'language' scritto in altri modi
                language_skill_str = f"{skillname} ({proficiency})"
                lingue_skills.append(language_skill_str)

        cluster_top = max(cluster_punteggio, key=cluster_punteggio.get) if cluster_punteggio else "Nessuna skill"

        return {
            "cluster_dominante": cluster_top,
            "popolazione_categorie": cat_conto,
            "lingue_skills": lingue_skills
        }


#############################################################################################################
# Questa è la sezione di gestione e implementazione del codice. Coordina le sezioni precedenti per compiere il
# task objective del programma
#############################################################################################################

def censimento(lista_email: List[str]) -> List[Dict[str, Any]]:
    """
    Questa funzione coordina il processo di estrazione dati con il processo di analisi dati
    Input - la lista di email degli impiegati a cui siamo interessati
    Output - un dizionario pulito per ogni collega con chiavi email; cv presente; aggiornamento cv; presenza di skill;
             numero totale di skill; cluster dominante; skill in ogni categoria; lingue parlate; clusters
    """
    print(f"Avvio censimento di {len(lista_email)} impiegati")

    sessione_attiva = create_session()
    report: List[Dict[str, Any]] = []  # il report finale di tutti i dipendenti
    fallimenti = []

    # questo ci aiuterà a tenere meglio traccia di eventuali errori per rendere il debugging più facile
    controllore = {
        "successi": 0,
        "fallimenti_rete": 0,
        "fallimenti_analisi": 0
    }

    for indice, email in enumerate(lista_email, start=1):
        print(f"Elaborazione profilo {email}, eseguiti {indice} / {len(lista_email)} ")

        entrata_dati = estrattore_dati(email, sessione_attiva)  # estraiamo i dati usando lo url: l'output a questo punto è il dizionario pacchetto_dati
        if not entrata_dati:
            controllore["fallimenti_rete"] += 1
            fallimenti.append(email)
            continue

        try:
            profilo_org = Profile(**entrata_dati)
            analisi = SkillEval.cluster_top(profilo_org.skills)  # dall'oggetto di tipo Profile prendiamo i dati pertinenti all'analisi skill e cluster

            # Unificazione senza duplicati delle lingue (STAFFIT + DPN info + additionalLanguages)
            set_lingue = set()
            for l in analisi["lingue_skills"]:
                if l.strip():
                    set_lingue.add(l.strip().title())
            for l in profilo_org.info:
                if isinstance(l, str) and l.strip():
                    set_lingue.add(l.strip().title())
            if profilo_org.add_lingue.strip():
                for l in profilo_org.add_lingue.split(","):
                    if l.strip():
                        set_lingue.add(l.strip().title())

            # Raccolta di tutti i cluster unici dell'impiegato
            cluster_set = set()
            for sk in profilo_org.skills:
                cluster_set.update(sk.clusters)

            impiegato_completo = {
                "Email": str(profilo_org.email),
                "cv": profilo_org.cv,
                "aggiornamento_cv": profilo_org.cv_update,
                "presenza_di_skill": True if profilo_org.skills else False,
                "numero_tot_skills": len(profilo_org.skills),
                "categoria_top": analisi["cluster_dominante"],
                "Skill in categorie": analisi["popolazione_categorie"],
                "Lingue parlate": sorted(list(set_lingue)),
                "askmeabout": profilo_org.askmeabout,
                "clusters": sorted(list(cluster_set)),
                "skills_list": [sk.model_dump() for sk in profilo_org.skills]
            }

            report.append(impiegato_completo)
            controllore["successi"] += 1

        except Exception as err_analisi:
            print(f" [!] Errore durante l'analisi Pydantic per {email}: {err_analisi}")
            controllore["fallimenti_analisi"] += 1
            fallimenti.append(email)

        # questo blocco simula tempistiche di controllo umane in modo tale che il programma non venga bloccato da controlli di sicurezza
        if indice < len(lista_email):
            pausa = random.uniform(0.5, 1)
            time.sleep(pausa)

    print(f"Censimento di {len(lista_email)} profili completato")
    print(f"{controllore['successi']} profili sono stati analizzati con successo")
    print(f"Con {controllore['fallimenti_rete']} profili si è verificato un errore di rete")
    print(f"Con {controllore['fallimenti_analisi']} profili si è verificato un errore di analisi")
    print(f"I profili non riusciti sono: {fallimenti}")

    return report


############################################################################################################
# I risultati estratti dal programma verranno presentati in un foglio excel creato in questa prossima sezione
############################################################################################################

def export_to_excel(impiegati: List[Dict[str, Any]], output_path: str = 'Censimento_AI&Data.xlsx') -> str:
    """
    Esportiamo i risultati della nostra estrazione e pulizia dati su un foglio excel strutturato su due tab:
    1) Governance CV (monitoraggio aggiornamenti)
    2) Skills Dashboard (talent selection per i manager)
    input - impiegati: lista di profili di impiegati restituita dalla funzione censimento
            output_path: dove vuoi salvare il foglio excel
    output - il foglio excel compilato e salvato nella location specificata
    """
    if not impiegati:
        print('Non ci sono dati su impiegati da esportare')
        return ''

    # Identifichiamo l'universo globale dei cluster presenti in tutti i profili
    tutti_clusters = set()
    for impiegato in impiegati:
        tutti_clusters.update(impiegato.get("clusters", []))
    lista_cluster_ordinati = sorted(list(tutti_clusters))

    dati_hr = []
    dati_skills = []

    for impiegato in impiegati:
        # Tab 1: Governance CV
        dati_hr.append({
            "Email": impiegato.get("Email", ""),
            "CV Presente": "Sì" if impiegato.get("cv") else "No",
            "Ultimo Aggiornamento CV": str(impiegato.get("aggiornamento_cv") or "N/D"),
            "Presenza Skill": "Sì" if impiegato.get("presenza_di_skill") else "No",
            "Numero Totale Skill": impiegato.get("numero_tot_skills", 0),
            "Cluster Dominante": impiegato.get("categoria_top", "Nessuna skill")
        })

        # Tab 2: Skills Dashboard
        riga_skill: Dict[str, Any] = {
            "Email": impiegato.get("Email", ""),
            "Cluster Dominante": impiegato.get("categoria_top", "Nessuna skill"),
            "Lingue Parlate": ", ".join(impiegato.get("Lingue parlate", [])),
            "AskMeAbout": ", ".join(impiegato.get("askmeabout", []))
        }

        # Pre-popoliamo tutte le colonne cluster per evitare disallineamenti in Pandas
        mappa_cluster_skill: Dict[str, List[str]] = {c: [] for c in lista_cluster_ordinati}
        for sk in impiegato.get("skills_list", []):
            sk_str = f"{sk.get('skillname')} ({sk.get('prof')})"
            for c in sk.get("clusters", []):
                if c in mappa_cluster_skill:
                    mappa_cluster_skill[c].append(sk_str)

        for c in lista_cluster_ordinati:
            riga_skill[c] = ", ".join(mappa_cluster_skill[c])

        dati_skills.append(riga_skill)

    df_hr = pd.DataFrame(dati_hr)
    df_skills = pd.DataFrame(dati_skills)

    # Scrittura su due fogli separati tramite ExcelWriter
    with pd.ExcelWriter(output_path, engine='openpyxl') as writer:
        df_hr.to_excel(writer, sheet_name="Governance CV", index=False)
        df_skills.to_excel(writer, sheet_name="Skills Dashboard", index=False)

    # Formattazione automatica larghezza colonne e auto-filter con openpyxl
    wb = load_workbook(output_path)
    for ws in wb.worksheets:
        ws.auto_filter.ref = ws.dimensions
        for col in ws.columns:
            max_len = max(len(str(cell.value or '')) for cell in col)
            col_letter = col[0].column_letter
            ws.column_dimensions[col_letter].width = max(min(max_len + 3, 45), 11)

    wb.save(output_path)
    print(f"Foglio excel {output_path} creato con successo")
    return output_path


############################################################################################################
# Esecuzione principale
############################################################################################################

if __name__ == "__main__":
    lista_grezza = '''
    # inserisci lista email qui
    '''

    # Mantiene l'ordine originale ed elimina eventuali duplicati
    lista = list(dict.fromkeys(
        email.strip()
        for email in lista_grezza.strip().split("\n")
        if email.strip() and not email.strip().startswith("#")
    ))

    test = censimento(lista_email=lista)
    if test:
        foglio = export_to_excel(test)
