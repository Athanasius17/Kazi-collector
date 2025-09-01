import requests
from bs4 import BeautifulSoup
import datetime
import openpyxl
import time
import logging
import smtplib
import os
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders
from urllib.parse import urljoin, urlparse

# Set up
logging.basicConfig(level=logging.INFO)
logger = logging.getLogger(__name__)

# EMAIL CONFIGURATION 
EMAIL_CONFIG = {
    'sender_email': 'kazicollector1@gmail.com',  
    'sender_password': 'ivrt ijur oidt lfdf',      
    'recipient_email': 'bscnrb220022@spu.ac.ke',
    'smtp_server': 'smtp.gmail.com',
    'smtp_port': 587
}

# Today's date
today = datetime.date.today().isoformat()

# Workbook
workbook = openpyxl.Workbook()
sheet = workbook.active
sheet.title = "Job Listings"
sheet.append(["Title", "Company", "Location", "Link", "Date Scraped"])

# Request headers 
headers = {
    'User-Agent': 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/91.0.4472.124 Safari/537.36'
}

def send_email_with_attachment(file_path, total_jobs, job_category, recipient_email=None):
    """Send email with Excel file attachment."""
    try:
        # Create message
        msg = MIMEMultipart()
        msg['From'] = EMAIL_CONFIG['sender_email']
        
        # Use the recipient_email parameter if provided, otherwise use default from config
        if recipient_email:
            msg['To'] = recipient_email
        else:
            msg['To'] = EMAIL_CONFIG['recipient_email']
            
        msg['Subject'] = f"Kazi Jobs Report - {total_jobs} {job_category.title()} Positions Found ({today})"
        
        # Email body
        body = f"""

KAZI COLLECTOR has completed scraping successfully across all sites.

  Results Summary:
• Total Jobs Found: {total_jobs}
• Job Category: {job_category.title()}
• Date: {today}

 The Excel file with all job details is attached.

Sites Scraped:
✓ BrighterMonday ({job_category} positions)
✓ JobWebKenya ({job_category} jobs)
✓ CareerPointKenya ({job_category} jobs)

Best regards,
KAZI COLLECTOR
        """
        
        msg.attach(MIMEText(body, 'plain'))
        
        # Attach Excel file
        if os.path.exists(file_path):
            with open(file_path, "rb") as attachment:
                part = MIMEBase('application', 'octet-stream')
                part.set_payload(attachment.read())
            
            encoders.encode_base64(part)
            part.add_header(
                'Content-Disposition',
                f'attachment; filename= {os.path.basename(file_path)}'
            )
            msg.attach(part)
        
        # Send email
        server = smtplib.SMTP(EMAIL_CONFIG['smtp_server'], EMAIL_CONFIG['smtp_port'])
        server.starttls()
        server.login(EMAIL_CONFIG['sender_email'], EMAIL_CONFIG['sender_password'])
        text = msg.as_string()
        
        # Send to the specified recipient (either custom or default)
        recipient = recipient_email if recipient_email else EMAIL_CONFIG['recipient_email']
        server.sendmail(EMAIL_CONFIG['sender_email'], recipient, text)
        server.quit()
        
        logger.info(f" Email sent successfully to {recipient}")
        print(f"\n Email sent successfully to {recipient}")
        return True
        
    except Exception as e:
        logger.error(f" Failed to send email: {e}")
        print(f"\n Failed to send email: {e}")
        return False

def safe_request(url, max_retries=3, delay=1):
    """Make a safe HTTP request with retries and error handling."""
    for attempt in range(max_retries):
        try:
            response = requests.get(url, headers=headers, timeout=10)
            if response.status_code == 200:
                return response
            else:
                logger.warning(f"HTTP {response.status_code} for {url}")
        except requests.exceptions.RequestException as e:
            logger.warning(f"Request failed (attempt {attempt + 1}): {e}")
            if attempt < max_retries - 1:
                time.sleep(delay * (attempt + 1))  # Exponential backoff
    return None

def scrape_brightermonday(job_category):
    """Scrape BrighterMonday job listings based on user input."""
    # Replace spaces with '+' for URL
    search_term = job_category.replace(" ", "+")
    search_url = f"https://www.brightermonday.co.ke/jobs?q={search_term}"
    
    logger.info(f"Starting BrighterMonday scraper for '{job_category}'...")
    print(f"BrighterMonday {job_category.title()} Jobs:\n")
    
    response = safe_request(search_url)
    
    if not response:
        logger.error("Failed to load BrighterMonday job list page.")
        return
    
    soup = BeautifulSoup(response.text, "html.parser")
    job_links = soup.find_all("link", rel="prerender")
    
    if not job_links:
        logger.warning("No job links found. The site structure may have changed.")
        return
    
    logger.info(f"Found {len(job_links)} job links")
    
    # Process each job link
    for i, link in enumerate(job_links):
        job_url = link.get("href")
        logger.info(f"Processing job {i+1}/{len(job_links)}: {job_url}")
        
        time.sleep(1)  # Rate limiting
        
        job_resp = safe_request(job_url)
        if not job_resp:
            continue
        
        try:
            job_soup = BeautifulSoup(job_resp.text, "html.parser")
            
            # Extract title and company
            title_tag = job_soup.find("title")
            if title_tag:
                full_title = title_tag.get_text(strip=True)
                if " at " in full_title:
                    job_title, rest = full_title.split(" at ", 1)
                    company, *_ = rest.split("|", 1)
                else:
                    job_title = full_title
                    company = "N/A"
            else:
                job_title = "N/A"
                company = "N/A"
            
            # Extract location
            location_meta = job_soup.find("meta", property="og:title")
            if location_meta and "in" in location_meta.get("content", ""):
                parts = location_meta["content"].split(" in ")
                raw_location = parts[1] if len(parts) > 1 else "Nairobi"
                location = "Remote" if raw_location.strip() == "Rest of Kenya" else raw_location.strip()
            else:
                location = "Nairobi"
            
            # Print and append
            print("Title:", job_title)
            print("Company:", company.strip() if company != "N/A" else company)
            print("Location:", location)
            print("Link:", job_url)
            print("-" * 40)
            sheet.append([job_title, company.strip() if company != "N/A" else company, location, job_url, today])
            
        except Exception as e:
            logger.error(f"Error processing job {job_url}: {e}")
            continue

def extract_job_details_generic(job_soup, site_name):
    """Generic job details extraction for various sites."""
    job_title = "N/A"
    company = "N/A"
    location = "Nairobi"
    
    # Try multiple methods to extract job title
    title_selectors = [
        "h1",
        ".job-title",
        "[class*='title']",
        "title"
    ]
    
    for selector in title_selectors:
        try:
            if selector == "title":
                title_elem = job_soup.find("title")
                if title_elem:
                    full_title = title_elem.get_text(strip=True)
                    # Clean up title
                    if " - " in full_title:
                        job_title = full_title.split(" - ")[0].strip()
                    elif " | " in full_title:
                        job_title = full_title.split(" | ")[0].strip()
                    else:
                        job_title = full_title[:100]  # Limit length
                    break
            else:
                title_elem = job_soup.select_one(selector)
                if title_elem:
                    job_title = title_elem.get_text(strip=True)[:100]
                    break
        except:
            continue
    
    # Extract company
    company_selectors = [
        ".company",
        ".company-name", 
        "[class*='company']",
        ".employer"
    ]
    
    for selector in company_selectors:
        try:
            company_elem = job_soup.select_one(selector)
            if company_elem:
                company = company_elem.get_text(strip=True)[:100]
                break
        except:
            continue
    
    # Try to extract location
    location_selectors = [
        ".location",
        "[class*='location']",
        ".address"
    ]
    
    for selector in location_selectors:
        try:
            location_elem = job_soup.select_one(selector)
            if location_elem:
                location = location_elem.get_text(strip=True)[:50]
                break
        except:
            continue
    
    # If still default values, try meta tags
    if company == "N/A":
        company_meta = job_soup.find("meta", property="og:site_name")
        if company_meta:
            company = company_meta.get("content", "N/A")[:100]
    
    return job_title, company, location

def extract_job_details_careerpointkenya(job_soup, job_url):
    """Improved job details extraction for CareerPointKenya."""
    job_title = "N/A"
    company = "N/A"
    location = "Nairobi"
    
    # Method 1: Try to get title from h1 with class entry-title
    title_selectors = [
        "h1.entry-title",
        "h1.post-title", 
        "h1",
        ".entry-title",
        ".post-title"
    ]
    
    for selector in title_selectors:
        try:
            title_elem = job_soup.select_one(selector)
            if title_elem and title_elem.get_text(strip=True):
                job_title = title_elem.get_text(strip=True)
                break
        except:
            continue
    
    # Fallback to page title
    if job_title == "N/A":
        title_tag = job_soup.find("title")
        if title_tag:
            full_title = title_tag.get_text(strip=True)
            # Clean up common patterns
            if " - Career Point Kenya" in full_title:
                job_title = full_title.replace(" - Career Point Kenya", "").strip()
            elif " | Career Point Kenya" in full_title:
                job_title = full_title.replace(" | Career Point Kenya", "").strip()
            else:
                job_title = full_title[:100]
    
    # Extract company information
    content_selectors = [
        ".entry-content",
        ".post-content", 
        "article",
        ".content"
    ]
    
    content_div = None
    for selector in content_selectors:
        content_div = job_soup.select_one(selector)
        if content_div:
            break
    
    if content_div:
        # Look for company mentions in various formats
        content_text = content_div.get_text()
        
        # Common patterns for company information
        company_patterns = [
            r"Company:\s*([^\n\r]+)",
            r"Employer:\s*([^\n\r]+)", 
            r"Organization:\s*([^\n\r]+)",
            r"Client:\s*([^\n\r]+)",
            r"About\s+([^:]+):",
            r"([A-Z][a-zA-Z\s&]+(?:Ltd|Limited|Inc|Corporation|Company))"
        ]
        
        import re
        for pattern in company_patterns:
            match = re.search(pattern, content_text, re.IGNORECASE)
            if match:
                potential_company = match.group(1).strip()
                if len(potential_company) > 2 and len(potential_company) < 100:
                    company = potential_company
                    break
        
        # Look for location information
        location_patterns = [
            r"Location:\s*([^\n\r]+)",
            r"Based in:\s*([^\n\r]+)",
            r"Nairobi|Mombasa|Kisumu|Nakuru|Eldoret|Thika|Machakos"
        ]
        
        for pattern in location_patterns:
            match = re.search(pattern, content_text, re.IGNORECASE)
            if match:
                if "Location:" in pattern or "Based in:" in pattern:
                    location = match.group(1).strip()[:50]
                else:
                    location = match.group(0).title()
                break
    
    # Clean up extracted data
    if company == "N/A" or not company.strip():
        company = "See Job Details"
    
    if not location or location == "N/A":
        location = "Nairobi"
    
    return job_title, company, location

def check_job_relevance(job_title, job_category):
    """Check if a job title is relevant to the searched category."""
    job_title_lower = job_title.lower()
    job_category_lower = job_category.lower()
    
    # Direct match
    if job_category_lower in job_title_lower:
        return True
    
    # Check individual words for meaningful matches
    category_words = job_category_lower.split()
    for word in category_words:
        if len(word) > 3 and word in job_title_lower:
            return True
    
    # Category-specific synonyms and related terms
    category_synonyms = {
        "nurse": ["nursing", "clinical", "healthcare", "medical", "rn", "registered nurse", "staff nurse", "icu", "ward"],
        "nursing": ["nurse", "clinical", "healthcare", "medical", "rn", "registered nurse", "staff nurse", "icu", "ward"],
        "engineer": ["engineering", "technical", "technician", "developer", "specialist"],
        "developer": ["development", "programmer", "software", "web", "mobile", "coding"],
        "manager": ["management", "supervisor", "lead", "director", "head", "coordinator"],
        "analyst": ["analysis", "data", "research", "business intelligence", "reporting"],
        "marketing": ["sales", "digital", "brand", "advertising", "social media", "seo"],
        "finance": ["financial", "accounting", "accountant", "budget", "treasury", "audit", "sales"],
        "teacher": ["teaching", "education", "instructor", "tutor", "lecturer", "trainer"],
        "driver": ["driving", "chauffeur", "transport", "delivery", "courier"],
        "sales": ["marketing", "business development", "account", "commercial", "retail"],
        "accountant": ["accounting", "finance", "bookkeeping", "audit", "tax", "cpa"],
        "hr": ["human resources", "recruitment", "talent", "people", "personnel"],
        "it": ["information technology", "tech", "computer", "network", "system", "software"],
    }
    
    # Check synonyms for the category
    for key in category_synonyms:
        if key == job_category_lower or job_category_lower in key:
            for synonym in category_synonyms[key]:
                if synonym in job_title_lower:
                    return True
    
    return False

def map_job_category_to_careerpoint_category(job_category):
    """Map user input to CareerPointKenya categories using synonyms."""
    job_category_lower = job_category.lower()
    
    # Define category mappings with URLs
    category_mappings = {
        'accounting': {
            'url': 'https://www.careerpointkenya.co.ke/category/accounting-jobs-in-kenya/',
            'synonyms': [
                'accounting', 'accountant', 'finance', 'financial', 'audit', 'auditor',
                'bookkeeping', 'bookkeeper', 'tax', 'taxation', 'cpa', 'acca',
                'treasury', 'budget', 'accounts', 'payable', 'receivable'
            ]
        },
        'engineering': {
            'url': 'https://www.careerpointkenya.co.ke/category/engineering-jobs-in-kenya/',
            'synonyms': [
                'engineering', 'engineer', 'civil', 'mechanical', 'electrical',
                'structural', 'construction', 'architect', 'technical', 'technician',
                'infrastructure', 'project engineer', 'site engineer'
            ]
        },
        'hr': {
            'url': 'https://www.careerpointkenya.co.ke/category/hr-jobs-in-kenya/',
            'synonyms': [
                'hr', 'human resources', 'human resource', 'recruitment', 'recruiter',
                'talent', 'people', 'personnel', 'training', 'learning', 'development',
                'employee', 'staff', 'organizational'
            ]
        },
        'it': {
            'url': 'https://www.careerpointkenya.co.ke/category/it-jobs-in-kenya/',
            'synonyms': [
                'it', 'information technology', 'software', 'developer', 'programmer',
                'tech', 'technology', 'computer', 'coding', 'web', 'mobile',
                'database', 'network', 'system', 'cyber', 'security', 'data',
                'analyst', 'devops', 'frontend', 'backend', 'fullstack',
                'ui', 'ux', 'digital', 'automation', 'cloud', 'ai'
            ]
        },
        'banking': {
            'url': 'https://www.careerpointkenya.co.ke/category/banking-jobs-in-kenya/',
            'synonyms': [
                'banking', 'bank', 'banker', 'credit', 'loan', 'mortgage',
                'financial services', 'microfinance', 'investment', 'portfolio',
                'risk', 'compliance', 'relationship manager', 'teller'
            ]
        },
        'customer-service': {
            'url': 'https://www.careerpointkenya.co.ke/category/customer-service-jobs-in-kenya/',
            'synonyms': [
                'customer service', 'customer care', 'call center', 'support',
                'helpdesk', 'client service', 'customer support', 'service',
                'receptionist', 'front desk', 'customer relations'
            ]
        }
    }
    
    # Check for direct matches or synonyms
    for category, data in category_mappings.items():
        # Check if user input matches any synonym
        for synonym in data['synonyms']:
            if synonym in job_category_lower or job_category_lower in synonym:
                logger.info(f"Mapped '{job_category}' to CareerPointKenya category: {category}")
                return category, data['url']
    
    # If no specific match found, try partial matching
    for category, data in category_mappings.items():
        for synonym in data['synonyms']:
            words = job_category_lower.split()
            synonym_words = synonym.split()
            
            # Check if any word from user input matches any word from synonym
            if any(word in synonym_words or any(syn_word in word for syn_word in synonym_words) for word in words):
                logger.info(f"Partially mapped '{job_category}' to CareerPointKenya category: {category}")
                return category, data['url']
    
    # If no match found, return None
    logger.warning(f"No CareerPointKenya category found for '{job_category}'")
    return None, None

def scrape_careerpointkenya_search(job_category):
    """Scrape CareerPointKenya using category-based approach."""
    logger.info(f"Starting CareerPointKenya scraper for '{job_category}'...")
    print(f"\nCareerPointKenya {job_category.title()} Jobs:\n")
    
    # Map user input to CareerPointKenya category
    mapped_category, category_url = map_job_category_to_careerpoint_category(job_category)
    
    if not category_url:
        logger.warning(f"No suitable CareerPointKenya category found for '{job_category}'")
        print(f"No {job_category} jobs currently available on CareerPointKenya")
        return
    
    print(f"Searching in CareerPointKenya {mapped_category.upper()} category...")
    
    all_job_links = []
    
    # Scrape the specific category 
    for page_num in range(1, 4):  # Check first 3 pages
        if page_num == 1:
            page_url = category_url
        else:
            # Handle different URL structures for pagination
            if category_url.endswith('/'):
                page_url = f"{category_url}page/{page_num}/"
            else:
                page_url = f"{category_url}/page/{page_num}/"
        
        logger.info(f"Checking {mapped_category} page {page_num}: {page_url}")
        response = safe_request(page_url)
        
        if not response:
            logger.warning(f"Failed to load page {page_num}")
            continue
        
        soup = BeautifulSoup(response.text, "html.parser")
        job_links_found = 0
        
        # Look for job post links using the working pattern
        job_containers = soup.find_all("a", href=True)
        
        for container in job_containers:
            href = container.get("href")
            if href and "careerpointkenya.co.ke" in href:
                # Use the same filtering logic as the working code
                if not any(skip in href for skip in [
                    "/category/", "/tag/", "/author/", "/page/", 
                    "/jobs/", "/free-job-advertising/", "/cv-writing/",
                    "/register", "/login", "/contact", "/about",
                    "/skills-", "/top-", "/how-to", "/tips-", "/guide"
                ]):
                    # Check if it's a proper job post URL (contains date pattern)
                    if any(year in href for year in ["2024/", "2025/"]) and "job" in href.lower():
                        # Additional filter to ensure it's not a blog post
                        if not any(blog_word in href.lower() for blog_word in [
                            "skills", "tips", "guide", "how-to", "top-", "best-", "interview"
                        ]):
                            if href not in all_job_links:
                                all_job_links.append(href)
                                job_links_found += 1
        
        logger.info(f"Found {job_links_found} job links on {mapped_category} page {page_num}")
        
        # If we found jobs, continue to next page, otherwise stop
        if job_links_found == 0:
            break
    
    if not all_job_links:
        logger.warning(f"No job links found in CareerPointKenya {mapped_category} category")
        print(f"No {job_category} jobs currently available in CareerPointKenya {mapped_category} category")
        return
    
    logger.info(f"Found {len(all_job_links)} total job links in {mapped_category} category")
    
    # Process jobs using the working code approach
    jobs_processed = 0
    
    for i, job_url in enumerate(all_job_links[:20]):  # Process first 20 jobs
        time.sleep(1)  # Rate limiting
        
        job_resp = safe_request(job_url)
        if not job_resp:
            continue
        
        try:
            job_soup = BeautifulSoup(job_resp.text, "html.parser")
            job_title, company, location = extract_job_details_careerpointkenya(job_soup, job_url)
            
            # Basic validation 
            if job_title and job_title != "N/A" and len(job_title.strip()) > 3:
                # Skip obvious non-job pages
                non_job_indicators = [
                    "free job advertising", "cv writing", "interview questions",
                    "jobs in kenya", "common job interview", "job search tips",
                    "how to", "tips for", "guide to"
                ]
                
                job_title_lower = job_title.lower()
                is_actual_job = not any(indicator in job_title_lower for indicator in non_job_indicators)
                
                if is_actual_job:
                    # Only apply strict filtering for very broad searches
                    should_include = True
                    
                    # For very specific searches, add light relevance checking
                    if len(job_category.split()) > 1:  # Multi-word searches like "software developer"
                        category_words = job_category.lower().split()
                        title_lower = job_title.lower()
                        
                        # Check if at least one word from the search appears in the title
                        word_match = any(word in title_lower for word in category_words if len(word) > 2)
                        should_include = word_match or jobs_processed < 5  # Always show first 5
                    
                    if should_include:
                        logger.info(f"Adding CareerPointKenya {mapped_category} job: {job_title}")
                        print("Title:", job_title)
                        print("Company:", company)
                        print("Location:", location)
                        print("Link:", job_url)
                        print("-" * 40)
                        sheet.append([job_title, company, location, job_url, today])
                        jobs_processed += 1
                    else:
                        logger.info(f"Skipping less relevant job: {job_title}")
                else:
                    logger.info(f"Skipping non-job page: {job_title}")
            else:
                logger.info(f"Skipping invalid job data from: {job_url}")
            
        except Exception as e:
            logger.error(f"Error processing CareerPointKenya job {job_url}: {e}")
            continue
    
    if jobs_processed == 0:
        logger.warning(f"No valid {job_category} jobs found in CareerPointKenya {mapped_category} category")
        print(f"No relevant {job_category} jobs found in CareerPointKenya {mapped_category} category")
    else:
        logger.info(f"Successfully scraped {jobs_processed} {job_category} jobs from CareerPointKenya {mapped_category} category")
        print(f"\n Found {jobs_processed} jobs in CareerPointKenya {mapped_category.upper()} category")

def scrape_jobwebkenya_search(job_category):
    """Scrape JobWebKenya based on user input."""
    # Replace spaces with '+' for URL
    search_term = job_category.replace(" ", "+")
    search_url = f"https://jobwebkenya.com/?s={search_term}"
    
    logger.info(f"Starting JobWebKenya scraper for '{job_category}'...")
    print(f"\nJobWebKenya {job_category.title()} Jobs:\n")
    
    all_job_links = []
    
    response = safe_request(search_url)
    if not response:
        logger.error("Failed to load JobWebKenya search page")
        return
    
    soup = BeautifulSoup(response.text, "html.parser")
    
    # Look for actual job posting links
    job_containers = soup.find_all("a", href=True)
    
    for container in job_containers:
        href = container.get("href")
        if href and "/jobs/" in href and "jobwebkenya.com" in href:
            # Skip social media links, category pages, tag pages
            if not any(skip in href.lower() for skip in [
                "facebook.com", "twitter.com", "linkedin.com", "job-category", 
                "sharer", "submit-cvs", "massive-recruitment", "job-tag/",
                "/tag/", "/category/", "/?s=", "/page/"
            ]):
                # Additional check: URL should contain actual job identifiers
                if len(href.split('/')) >= 5:  # Proper job URLs have multiple path segments
                    if href not in all_job_links:
                        all_job_links.append(href)
    
    if not all_job_links:
        logger.warning("No specific job links found on JobWebKenya")
        return
    
    logger.info(f"Found {len(all_job_links)} job links on JobWebKenya")
    
    jobs_found = 0
    max_jobs = 15
    
    # Process jobs
    for i, job_url in enumerate(all_job_links[:30]):  # Check more links
        if jobs_found >= max_jobs:
            break
            
        time.sleep(1)
        
        job_resp = safe_request(job_url)
        if not job_resp:
            continue
        
        try:
            job_soup = BeautifulSoup(job_resp.text, "html.parser")
            job_title, company, location = extract_job_details_generic(job_soup, "JobWebKenya")
            
            # Filter out invalid job titles
            invalid_titles = [
                "jobs tagged", "job tag", "category", "page not found", 
                "search results", "404", "error", "home", "homepage"
            ]
            
            # Check if this is a valid job posting
            is_valid_job = True
            job_title_lower = job_title.lower()
            
            # Skip if title contains invalid keywords
            if any(invalid in job_title_lower for invalid in invalid_titles):
                is_valid_job = False
            
            # Skip if title is too short or generic
            if len(job_title.strip()) < 5 or job_title.strip() in ["N/A", "Job", "Jobs"]:
                is_valid_job = False
            
            # Add valid jobs only
            if is_valid_job:
                logger.info(f"Processing JobWebKenya job {jobs_found + 1}: {job_title}")
                print("Title:", job_title)
                print("Company:", company)
                print("Location:", location)
                print("Link:", job_url)
                print("-" * 40)
                sheet.append([job_title, company, location, job_url, today])
                jobs_found += 1
            
        except Exception as e:
            logger.error(f" Error processing JobWebKenya job {job_url}: {e}")
            continue
    
    if jobs_found == 0:
        logger.warning(f"No valid jobs found on JobWebKenya for '{job_category}'")
    else:
        logger.info(f"Successfully scraped {jobs_found} jobs from JobWebKenya")

def scrape_other_job_sites(job_category):
    """Scrape JobWebKenya and CareerPointKenya with user input."""
    scrape_jobwebkenya_search(job_category)
    scrape_careerpointkenya_search(job_category)

# Main execution
if __name__ == "__main__":
    try:
        # Check email configuration
        if EMAIL_CONFIG['sender_email'] == 'YOUR_NEW_GMAIL@gmail.com':
            print(" WARNING: Please update EMAIL_CONFIG with your Gmail credentials!")
            print("1. Replace 'YOUR_NEW_GMAIL@gmail.com' with your new Gmail address")
            print("2. Replace 'YOUR_APP_PASSWORD' with your 16-character app password")
            print("3. Follow the setup instructions to create app password")
            exit()
        
        # Get user input for job category
        print("=" * 60)
        print(" KAZI COLLECTOR - Universal Job Scraper")
        print("=" * 60)
        print("Examples of job categories you can search for:")
        print("• marketing")
        print("• finance") 
        print("• nursing")
        print("• accounting")
        print("• sales")
        print("• customer service")
        print("• human resources")
        print("• software developer")
        print("• project manager")
        print("-" * 40)
        
        job_category = input("Please enter the job category you want to scrape: ").strip()
        
        if not job_category:
            print(" No job category provided. Exiting...")
            exit()
        
        print(f"\n Starting job search for: '{job_category.title()}'")
        print("=" * 60)
        
        # Count total jobs for email
        initial_row_count = sheet.max_row
        
        scrape_brightermonday(job_category)
        scrape_other_job_sites(job_category)
        
        # Calculate total jobs found
        total_jobs = sheet.max_row - initial_row_count
        
        # Save Excel file with error handling
        filename = None
        try:
            # Include job category in filename
            safe_category = job_category.replace(" ", "_").replace("/", "_")
            filename = f"kazi_jobs_{safe_category}_{today}.xlsx"
            workbook.save(filename)
            print(f"\n All job data saved to {filename}")
        except PermissionError:
            # If file is open, save with timestamp
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_category = job_category.replace(" ", "_").replace("/", "_")
            filename = f"kazi_jobs_{safe_category}_{timestamp}.xlsx"
            workbook.save(filename)
            print(f"\n File was open, saved as: {filename}")
        
        # Send email with attachment
        if filename and total_jobs > 0:
            send_email_with_attachment(filename, total_jobs, job_category)
        elif total_jobs == 0:
            print(f"\n No email sent - no {job_category} jobs found")
        else:
            print("\n No email sent - file save failed")
        
        print(f"\n Job scraping completed!")
        print(f" Total {job_category} jobs found: {total_jobs}")
        
    except Exception as e:
        logger.error(f"Script failed: {e}")
        # Still try to save whatever data I got with timestamp
        try:
            timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
            safe_category = job_category.replace(" ", "_").replace("/", "_") if 'job_category' in locals() else "unknown"
            filename = f"kazi_jobs_{safe_category}_partial_{timestamp}.xlsx"
            workbook.save(filename)
            print(f"Partial data saved as: {filename}")
            
            # Try to send partial results
            total_jobs = sheet.max_row - 1  # Subtract header row
            if total_jobs > 0:
                send_email_with_attachment(filename, f"{total_jobs} (partial)", job_category)
        except:
            logger.error("Could not save any data")

