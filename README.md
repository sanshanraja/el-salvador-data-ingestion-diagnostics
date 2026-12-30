# El Salvador Pharmaceutical Data Ingestion Diagnostics

## 1. Project Overview

This repository documents the technical investigation and multiple data acquisition approaches developed for extracting pharmaceutical regulatory and pricing information from El Salvador's Superintendencia de Regulación Sanitaria (SRS) platform.

**Source:** https://info.srs.gob.sv/

**Primary objectives:**

- Pharmaceutical product information extraction.
- Registration number and active ingredient mapping.
- CHM and PVMP pricing extraction.
- Scalable and reliable data acquisition.
- Automated data validation and reconciliation.

## 2. Previously Successful Architecture – August 2026

The original regulatory platform exposed structured JSON responses through REST API endpoints.

The Python-based ingestion pipeline successfully extracted pharmaceutical product information, registration details, CHM and PVMP pricing directly from the backend.

### Original Technical Approach

- Python Requests and cURL.
- REST API-based data acquisition.
- JSON response parsing.
- Product ID-based endpoint mapping.
- Pagination and batch processing.
- Retry mechanisms and checkpoint recovery.
- CSV and Excel output generation.

### Original API Structure

Base URL:

`https://apiconsulta.srs.gob.sv/public/`

Endpoints:

- `/productos`
- `/productos/{ID}/reg`
- `/productos/{ID}/chm`
- `/productos/{ID}/precios`

This architecture enabled automated extraction without requiring browser-based navigation for individual pharmaceutical products.

## 3. Architectural Changes – December 2026

The regulatory platform underwent architectural changes, introducing Laravel Livewire-based components and server-rendered content.

Although certain product listing information remains accessible, the previous direct pricing acquisition workflow is no longer functioning as expected.

### Observed Changes

- Transition from conventional JSON pricing responses to server-rendered HTML content.
- Dynamic Livewire component updates.
- Pricing information embedded within document responses.
- Session-dependent browser interactions.
- Cloudflare security verification and WAF restrictions.

These changes introduced significant challenges to the existing automated ingestion pipeline.

## 4. Technical Approaches Investigated

### Approach 1: Original REST API Extraction

**Script:** `01_august_rest_api.py`

The previously successful extraction script is retained as a historical reference for understanding the original API architecture, product mapping and pricing extraction logic.

**Status:** Previously successful; current pricing acquisition requires an alternative approach.

### Approach 2: Selenium Browser Automation

**Script:** `02_selenium_verification_issue.py`

Browser-based automation was investigated to extract information from dynamically rendered product pages.

**Observed challenges:**

- Repeated Cloudflare browser verification.
- Verification loops during automated sessions.
- Interrupted browser navigation.
- Unreliable access to product pricing information.

**Status:** Blocked by security verification challenges.

### Approach 3: HAR-Based Pricing Extraction

**Script:** `03_har_pricing_extraction.py`

HTTP Archive (HAR) files captured during authorized browser sessions were analyzed to identify and extract pharmaceutical pricing information from network responses.

The offline processing approach supports:

- Network response parsing.
- Pricing information extraction.
- Product URL mapping.
- Excel output generation.
- Pending record identification.
- Extraction audit and reconciliation.

The collector does not require direct website requests or replaying authentication cookies or tokens.

**Status:** Pricing extraction from captured responses is feasible. Manual HAR acquisition remains a scalability bottleneck.

### Approach 4: Livewire and HAR Workflow Diagnostics

**Script:** `04_livewire_diagnostics.py`

Further investigation focuses on the revised platform architecture and the feasibility of acquiring and processing pricing responses through authorized browser workflows.

**Status:** Experimental; a reliable end-to-end acquisition workflow remains unresolved.

## 5. Current Technical Blockers

- Cloudflare WAF-related access restrictions.
- HTTP 403 responses.
- Repeated browser verification challenges.
- Dynamic Laravel Livewire interactions.
- Lack of a confirmed replacement for the previous direct pricing API.
- Manual HAR acquisition limitations.
- Difficulty scaling the acquisition process for recurring pharmaceutical data updates.

The primary engineering bottleneck is reliable data acquisition rather than downstream parsing, transformation or validation.

## 6. Target Pipeline Architecture

SRS Regulatory Platform

↓

Authorized Data Acquisition Layer

↓

Raw HTML / JSON / HAR Responses

↓

Python Extraction and Transformation

↓

Pricing Mapping and Validation

↓

Deduplication and Reconciliation

↓

Structured Pharmaceutical Master Dataset

## 7. Technical Assistance Requested

The purpose of sharing this repository is to obtain technical guidance and evaluate alternative approaches for:

- Reliable acquisition from the revised Laravel Livewire platform.
- Understanding Cloudflare-related access failures.
- Identifying officially supported data access mechanisms.
- Evaluating compliant browser-based acquisition workflows.
- Reducing manual HAR collection.
- Building a scalable and maintainable incremental ingestion pipeline.

## 8. Technology Stack

- Python
- Requests
- Selenium
- Playwright
- Pandas
- REST APIs
- JSON
- HTML Parsing
- Laravel Livewire
- HAR Network Analysis
- Excel and CSV Processing
- ETL Pipeline Development

## 9. Repository Structure

| File | Description |
|---|---|
| README.md | Project documentation and technical investigation |
| .gitignore | Python repository exclusions |
| 01_august_rest_api.py | Historical REST API extraction |
| 02_selenium_verification_issue.py | Browser automation and verification diagnostics |
| 03_har_pricing_extraction.py | HAR-based pricing extraction |
| 04_livewire_diagnostics.py | Additional acquisition workflow diagnostics |

## 10. Current Project Status

**Historical REST API extraction:** Successful

**Current pricing acquisition:** Unresolved

**Offline HAR pricing extraction:** Feasible

**Fully automated and scalable ingestion:** Pending

## 11. Compliance and Security

This repository is intended for technical investigation and authorized engineering review. All proposed acquisition workflows should respect applicable access policies, rate limits, security controls and organizational requirements.

Authentication credentials, session cookies, access tokens, confidential datasets and client-specific information must not be included in the repository.
