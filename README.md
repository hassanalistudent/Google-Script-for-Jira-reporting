# Jira Automated Reporting with Google Apps Script

## Project Overview

This project is a custom Google Apps Script solution designed to automate data extraction and reporting from Jira using REST APIs.

The main objective is to retrieve project-related information, process structured API responses, and transform raw data into organized reporting outputs without relying on expensive third-party reporting connectors.

## Key Features

- **Jira API Integration:** Fetches project-related information using Jira REST APIs.
- **Automated Data Extraction:** Retrieves data programmatically from Jira.
- **Data Transformation:** Processes and transforms retrieved information into structured reporting formats.
- **Modular Architecture:** Separates data fetching, transformation, database operations, and utility functions.
- **Google Apps Script Automation:** Uses Google Apps Script to manage reporting workflows.
- **Custom Integration:** Reduces dependency on paid third-party reporting connectors.

## Technologies Used

- JavaScript
- Google Apps Script
- Jira REST API
- JSON
- Data Processing & Automation

## Project Structure

- `Dbfetch.js` – Database-related data fetching operations.
- `JIraUtils.js` – Jira utility functions.
- `Jirafetcher.js` – Jira API data extraction.
- `MenuBuilder.js` – Menu and interface functionality.
- `Transformer.js` – Data transformation and processing.

## Business Value

The solution demonstrates how custom API integrations and automation can replace subscription-based connectors and simplify business reporting workflows.

It provides a foundation for centralized reporting and improved visibility into project-related information.

## Developer

**Hassan Ali**

GitHub: https://github.com/hassanalistudent

---

*This project was developed as part of practical work involving API integration, business intelligence, and automated reporting.*
