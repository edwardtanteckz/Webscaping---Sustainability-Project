import sys

from module import (
    save_google_search_links, save_google_articles_from_search_links,
    save_qcintel_search_links, save_qcintel_articles_from_search_links,
    update_qcintel_data, download_qcintel_article_contents,
    save_proquest_search_links, save_proquest_articles_from_search_links
)
from util import logger
log = logger()

def main(args=None):
    # 1: Generate search links for Google, QCIntel, and Nexis
    if args == "1.1":
        log.info("[QCIntel Search] Starting QCIntel Search Link Generation...")
        save_qcintel_search_links()
        log.info("[QCIntel Search] search link generations completed.")
    elif args == "1.2":
        log.info("[ProQuest Search] Starting ProQuest Search Link Generation...")
        save_proquest_search_links()
        log.info("[ProQuest Search] search link generations completed.")
    elif args == "1.3":
        log.info("[Google Search] Starting Google Search Link Generation...")
        save_google_search_links()
        log.info("[Google Search] search link generations completed.")

    # 2: Extract links from Google, QCIntel, and Nexis search results
    elif args == "2.1":
        log.info("[QCIntel Search] Extracting article links from QCIntel search results...")
        save_qcintel_articles_from_search_links()
        log.info("QCIntel link extraction completed.")
    elif args == "2.2":
        log.info("[ProQuest Search] Extracting article links from ProQuest search results...")
        save_proquest_articles_from_search_links()
        log.info("ProQuest link extraction completed.")
    elif args == "2.3":
        log.info("[Google Search] Extracting article links from Google search results...")
        save_google_articles_from_search_links()
        log.info("Google link extraction completed.")

    # 3: Fixes
    elif args == "3.1":
        log.info("[QCIntel Update] Updating on article data...")
        download_qcintel_article_contents()
        update_qcintel_data()
        log.info("[QCIntel Search] Updated on article data.")


if __name__ == "__main__":
    if len(sys.argv) != 2:
        log.error("Invalid number of arguments.")
        log.error("Usage: python main.py <number>")
        log.error("1.1: Generates QCIntel search links")
        log.error("1.2: Generates ProQuest search links")
        log.error("1.3: Generates Google search links")
        log.error("2.1: Extract links from QCIntel search results")
        log.error("2.2: Extract links from ProQuest search results")
        log.error("2.3: Extract links from Google search results")
        log.error("3.1: Update QCIntel Data")
        sys.exit(1)
    main(sys.argv[1])