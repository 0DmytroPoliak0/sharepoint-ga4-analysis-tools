# SharePoint Usage Analysis with Google Analytics 4

Python and JavaScript scripts for analyzing SharePoint intranet usage with Google Analytics 4, including homepage click reports and traffic-source review.

**Built with** Python, JavaScript, Google Analytics 4 (GA4) Data API, pandas.

## Start here

- Start with the [homepage app report](app_stats.py) and [click reporting script](clicks_stats.py) for intranet activity reporting. Use the [source audit](audit_fhpulse_sources.py) to review traffic-source extracts.
- Use a development GA4 property or test extracts and update local input and output paths before running the scripts. Configure GA4 authentication outside the source tree.
- For recurring Excel reports and SharePoint upload, see the [GA4 reporting automation](https://github.com/0DmytroPoliak0/Automated-SharePoint-analytics-GA4-Python).

This source snapshot uses example environment settings. Supply the development tenant and app registration required by the project. Review deployment scripts in a test environment and use preview or inventory modes where available.

## Related projects

- [SharePoint developer workstation](https://github.com/0DmytroPoliak0/sharepoint-dev-workstation)
- [GA4 reporting automation](https://github.com/0DmytroPoliak0/Automated-SharePoint-analytics-GA4-Python)
