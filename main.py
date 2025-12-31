from selenium import webdriver
from selenium.webdriver.chrome.service import Service
from selenium.webdriver.chrome.options import Options
from selenium.webdriver.common.by import By
from selenium.webdriver.support.ui import WebDriverWait
from selenium.webdriver.support import expected_conditions as EC
from webdriver_manager.chrome import ChromeDriverManager
import pandas as pd
from datetime import datetime
import time

print("🚀 Le script démarre...")

# Configuration de Chrome
chrome_options = Options()
chrome_options.add_argument('--headless')  # Mode sans interface (enlevez cette ligne pour voir le navigateur)
chrome_options.add_argument('--no-sandbox')
chrome_options.add_argument('--disable-dev-shm-usage')
chrome_options.add_argument('--disable-blink-features=AutomationControlled')
chrome_options.add_argument('user-agent=Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36')

print("🌐 Initialisation du navigateur Chrome...")

try:
    # Installation automatique du driver
    service = Service(ChromeDriverManager().install())
    driver = webdriver.Chrome(service=service, options=chrome_options)
    print("✅ Navigateur Chrome initialisé avec succès!")
except Exception as e:
    print(f"❌ Erreur lors de l'initialisation du navigateur: {e}")
    print("\n💡 Assurez-vous que Chrome est installé sur votre PC")
    exit(1)

# URL Indeed Maroc
url = "https://ma.indeed.com/jobs?q=python+developer&l=morocco"

print(f"\n📡 Accès à la page Indeed...")

# Liste pour stocker les données
jobs_data = []

try:
    driver.get(url)
    print("✅ Page chargée!")
    
    # Attendre que la page charge complètement
    time.sleep(3)
    
    print("\n🔍 Recherche des offres d'emploi...\n")
    
    # Attendre que les cartes d'emploi soient visibles
    wait = WebDriverWait(driver, 10)
    
    # Plusieurs sélecteurs possibles pour Indeed
    job_cards = []
    
    try:
        job_cards = driver.find_elements(By.CSS_SELECTOR, 'div.job_seen_beacon')
    except:
        pass
    
    if not job_cards:
        try:
            job_cards = driver.find_elements(By.CSS_SELECTOR, 'td.resultContent')
        except:
            pass
    
    if not job_cards:
        try:
            job_cards = driver.find_elements(By.CSS_SELECTOR, 'div[class*="job"]')
        except:
            pass
    
    if not job_cards:
        print("❌ Aucune offre trouvée!")
        print("\n📸 Capture de ce qui est visible:")
        print(f"Titre de la page: {driver.title}")
        
        # Sauvegarder une capture d'écran pour debug
        driver.save_screenshot("debug_screenshot.png")
        print("📷 Screenshot sauvegardé: debug_screenshot.png")
        
        # Afficher le HTML pour debug
        with open("debug_page.html", "w", encoding="utf-8") as f:
            f.write(driver.page_source)
        print("📄 HTML sauvegardé: debug_page.html")
        
        driver.quit()
        exit(1)
    
    print(f"✅ {len(job_cards)} offres trouvées!\n")
    
    # Parcourir les offres
    for i, job in enumerate(job_cards[:10], 1):  # Limite à 10 offres
        print(f"{'='*70}")
        print(f"📌 OFFRE #{i}")
        print(f"{'='*70}")
        
        try:
            # Titre
            try:
                title = job.find_element(By.CSS_SELECTOR, 'h2.jobTitle span').text
            except:
                try:
                    title = job.find_element(By.CSS_SELECTOR, 'a.jcs-JobTitle').text
                except:
                    title = "Titre non disponible"
            
            # Entreprise
            try:
                company = job.find_element(By.CSS_SELECTOR, 'span[data-testid="company-name"]').text
            except:
                try:
                    company = job.find_element(By.CSS_SELECTOR, 'span.companyName').text
                except:
                    company = "Entreprise non mentionnée"
            
            # Localisation
            try:
                location = job.find_element(By.CSS_SELECTOR, 'div[data-testid="text-location"]').text
            except:
                try:
                    location = job.find_element(By.CSS_SELECTOR, 'div.companyLocation').text
                except:
                    location = "Localisation non mentionnée"
            
            # Salaire
            try:
                salary = job.find_element(By.CSS_SELECTOR, 'div.salary-snippet').text
            except:
                try:
                    salary = job.find_element(By.CSS_SELECTOR, 'span.salaryText').text
                except:
                    salary = "Salaire non mentionné"
            
            # Lien
            try:
                link = job.find_element(By.CSS_SELECTOR, 'a').get_attribute('href')
            except:
                link = "Lien non disponible"
            
            # Description courte (si disponible)
            try:
                description = job.find_element(By.CSS_SELECTOR, 'div.job-snippet').text
            except:
                description = "Description non disponible"
            
            # Affichage
            print(f"💼 Poste: {title}")
            print(f"🏢 Entreprise: {company}")
            print(f"📍 Localisation: {location}")
            print(f"💰 Salaire: {salary}")
            print(f"🔗 Lien: {link[:80]}..." if len(link) > 80 else f"🔗 Lien: {link}")
            print()
            
            # Ajouter les données à la liste
            jobs_data.append({
                'Numéro': i,
                'Titre du Poste': title,
                'Entreprise': company,
                'Localisation': location,
                'Salaire': salary,
                'Description': description[:200] + '...' if len(description) > 200 else description,
                'Lien': link,
                'Date de Scraping': datetime.now().strftime('%Y-%m-%d %H:%M:%S')
            })
            
        except Exception as e:
            print(f"⚠️  Erreur lors de l'extraction de l'offre #{i}: {e}")
            continue
    
    print(f"{'='*70}")
    print(f"✅ Extraction terminée!")
    print(f"{'='*70}\n")
    
    # Sauvegarder dans Excel
    if jobs_data:
        df = pd.DataFrame(jobs_data)
        
        # Nom du fichier avec date et heure
        filename = f"offres_indeed_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
        
        print(f"💾 Sauvegarde des données dans Excel...")
        
        # Créer le fichier Excel avec mise en forme
        with pd.ExcelWriter(filename, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Offres Indeed', index=False)
            
            # Obtenir la feuille de travail
            worksheet = writer.sheets['Offres Indeed']
            
            # Ajuster la largeur des colonnes
            for column in worksheet.columns:
                max_length = 0
                column = [cell for cell in column]
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(cell.value)
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column[0].column_letter].width = adjusted_width
        
        print(f"✅ Fichier Excel créé avec succès: {filename}")
        print(f"📊 Nombre d'offres sauvegardées: {len(jobs_data)}")
        print(f"📂 Emplacement: C:\\Users\\pc\\Desktop\\Python_Project\\scraping\\{filename}")
    else:
        print("⚠️  Aucune donnée à sauvegarder")

except Exception as e:
    print(f"\n❌ Erreur pendant l'exécution: {e}")
    import traceback
    traceback.print_exc()

finally:
    print("\n🔒 Fermeture du navigateur...")
    driver.quit()
    print("✅ Navigateur fermé!")
    print("\n" + "="*70)
    print("🎉 SCRIPT TERMINÉ AVEC SUCCÈS!")
    print("="*70)