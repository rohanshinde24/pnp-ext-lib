# pnp-ext-lib
PnP Modern Search Extensibility Library for USC

## Summary

This SharePoint Framework extension library provides intelligent search suggestions for USC's SharePoint environment. It includes a custom suggestion provider that uses NLP to understand user intent and provides contextual suggestions from FAQs, Training Videos, Reports, and Glossary content.

## Used SharePoint Framework Version

![version](https://img.shields.io/badge/version-1.21.1-green.svg)

## Applies to

- [SharePoint Framework](https://aka.ms/spfx)
- [Microsoft 365 tenant](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [PnP Modern Search](https://github.com/microsoft-search/pnp-modern-search)

> Get your own free development tenant by subscribing to [Microsoft 365 developer program](http://aka.ms/o365devprogram)

## Prerequisites

- SharePoint Framework 1.21.1 or later
- PnP Modern Search solution deployed
- Access to USC SharePoint lists (FAQs, Training, Reports, etc.)

## Solution

| Solution    | Author(s)                                               |
| ----------- | ------------------------------------------------------- |
| pnp-ext-lib | Rohan Shinde (USC) |

## Version history

| Version | Date             | Comments        |
| ------- | ---------------- | --------------- |
| 1.0     | January 2025     | Initial release with USC NLP Suggestions Provider |

## Disclaimer

**THIS CODE IS PROVIDED _AS IS_ WITHOUT WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING ANY IMPLIED WARRANTIES OF FITNESS FOR A PARTICULAR PURPOSE, MERCHANTABILITY, OR NON-INFRINGEMENT.**

---

## Minimal Path to Awesome

- Clone this repository
- Ensure that you are at the solution folder
- In the command-line run:
  - **npm install**
  - **gulp build**
  - **gulp bundle --ship**
  - **gulp package-solution --ship**
- Deploy the generated `.sppkg` file to your SharePoint App Catalog
- Configure PnP Search Box web part to use "USC NLP Suggestions" provider

## Features

This extension provides intelligent search suggestions with the following capabilities:

### USC NLP Suggestions Provider
- **Intent Recognition**: Understands user queries to determine if they're looking for training, glossary terms, reports, or general help
- **Contextual Suggestions**: Provides relevant suggestions based on query intent
- **Multi-Source Search**: Searches across multiple USC SharePoint lists:
  - FAQs
  - Training Videos (Cognos & Tableau)
  - Reports & Dashboards
  - Glossary Terms
  - Featured Resources
- **Smart Scoring**: Uses similarity algorithms and intent-based boosting for better relevance
- **Real-time Suggestions**: Provides up to 8 contextual suggestions as users type

### Supported Query Types
- **Training Queries**: "how to create reports", "training videos", "tutorial"
- **Glossary Queries**: "what is tableau", "define cognos", "meaning of vpn"
- **Report Queries**: "reports", "dashboard", "power automate"
- **General Queries**: Any search term with intelligent fallback

## Configuration

The extension is configured to work with USC's specific SharePoint lists. Key configuration points:

- **Sources**: Defined in `SiteDocsSuggestionsProvider.ts` - modify the `SOURCES` array to add/remove lists
- **Synonyms**: Expandable synonym dictionary for better matching
- **Scoring**: Adjustable similarity scoring and intent-based boosting

## References

- [Getting started with SharePoint Framework](https://docs.microsoft.com/en-us/sharepoint/dev/spfx/set-up-your-developer-tenant)
- [PnP Modern Search Documentation](https://microsoft-search.github.io/pnp-modern-search/)
- [PnP Modern Search Extensibility](https://microsoft-search.github.io/pnp-modern-search/extensibility/)
- [Microsoft 365 Patterns and Practices](https://aka.ms/m365pnp)
