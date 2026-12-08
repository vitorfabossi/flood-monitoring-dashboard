
<h1 align="center">Flood Monitoring Dashboard</h1>

<p align="center">
  Data Analytics | Business Intelligence | Data Visualization
</p>

<p align="center">
  <img src="https://img.shields.io/badge/Python-3776AB?style=for-the-badge&logo=python&logoColor=white"/>
  <img src="https://img.shields.io/badge/Pandas-150458?style=for-the-badge&logo=pandas&logoColor=white"/>
  <img src="https://img.shields.io/badge/Streamlit-FF4B4B?style=for-the-badge&logo=streamlit&logoColor=white"/>
  <img src="https://img.shields.io/badge/Plotly-3F4F75?style=for-the-badge&logo=plotly&logoColor=white"/>
</p>

---

## Project Overview

An interactive flood monitoring and data analytics dashboard designed to support public management and infrastructure planning.

Developed as part of the Data Science program at FIAP, this academic project explores how sensor data can be transformed into actionable insights through statistical analysis, interactive visualizations and performance indicators.

**Academic project:** Guardiões da Paulista — PBL Phase 5.

**Dataset:** Simulated sensor readings covering January to December 2025.

## Dashboard Preview

![Operational Dashboard](screenshots/operational.png)

## Business Problem

Public authorities need reliable information to identify critical water levels, investigate vulnerable regions and prioritize preventive infrastructure maintenance.

This dashboard provides an analytical environment for exploring these challenges through simulated historical data.

## Key Results

| Indicator | Result |
|---|---:|
| Sensor readings analyzed | 10,000 |
| Distinct sensor IDs | 10 |
| Regions analyzed | 5 |
| Critical readings | 996 |
| Critical reading percentage | 9.96% |
| Estimated critical time | 9.98% |
| Mean of latest sensor readings | 85.87 cm |
| Rainfall and water level correlation | 0.809 |
| Classification inconsistencies | 102 |

These results describe the simulated dataset and do not represent actual flood events.

## Dashboard Features

### Operational Analytics

- Interactive KPI cards
- Water level time series
- Critical threshold visualization
- Latest sensor readings
- Region, location type and date filters

### Tactical Analytics

- Regional and sensor rankings
- Pearson correlation analysis
- Rainfall and water level scatter plots
- Period comparisons

![Tactical Dashboard](screenshots/tactical.png)

### Strategic Analytics

- Monthly water level trends
- Critical reading frequency
- Regional heatmaps
- Infrastructure investigation priorities

![Strategic Dashboard](screenshots/strategic.png)

### Public Management Recommendations

Academic recommendations for preventive maintenance, drainage infrastructure and emergency response planning.

![Recommendations](screenshots/recommendations.png)

### Data Quality and Governance

- Dataset validation
- Classification consistency checks
- Data dictionary
- Transparent KPI calculation rules
- Filtered data export in CSV format

![Data Quality](screenshots/data-quality.png)

## My Contribution

My assigned role in the academic team was Data Visualization and Dashboard Development.

My area of responsibility included:

- Dashboard implementation and organization
- Integration of the team's prepared dataset
- Interactive data visualization
- KPI calculation and presentation
- Data quality indicators
- Analytical recommendations
- Local execution and visual validation

The dataset preparation and supporting statistical analyses were contributed by other team members.

## Technologies

| Technology | Purpose |
|---|---|
| Python | Application and analytical logic |
| Pandas | Data manipulation and analysis |
| NumPy | Numerical operations |
| Streamlit | Interactive dashboard |
| Plotly | Data visualization |
| OpenPyXL | Excel dataset integration |
| Git and GitHub | Version control |

## Project Structure

```text
flood-monitoring-dashboard/
├── data/
│   └── massa_dados_sensores_enchente_limpa.xlsx
├── screenshots/
│   ├── operational.png
│   ├── tactical.png
│   ├── strategic.png
│   ├── recommendations.png
│   └── data-quality.png
├── app.py
├── requirements.txt
├── .gitignore
└── README.md
```

## How to Run

Requirements: Python 3.10 or higher.

Clone the repository:

```bash
git clone https://github.com/vitorfabossi/flood-monitoring-dashboard.git
cd flood-monitoring-dashboard
```

Create a virtual environment:

```bash
python3 -m venv .venv
source .venv/bin/activate
```

Install dependencies:

```bash
python -m pip install -r requirements.txt
```

Run the application:

```bash
python -m streamlit run app.py
```

Open `http://localhost:8501` in your browser.

## Limitations

- The dataset is synthetic.
- The dashboard does not receive live sensor data.
- Critical time is an estimate based on intervals between readings.
- Correlation does not establish causation.
- Thresholds and recommendations are educational, not official emergency protocols.
- The application interface is currently in Brazilian Portuguese.


## AI-Assisted Development

ChatGPT was used as a learning and development assistant throughout the project, providing step-by-step technical guidance, explanations and debugging support.

The development process focused on understanding the analytical logic, implementing dashboard features and validating the application through practical testing.


## Acknowledgments

Developed as part of the FIAP Data Science program by the Guardiões da Paulista academic team.

Special thanks to Giovanna for data preparation and Filipe for the supporting statistical analysis, as well as the other team members involved in the project.

## Author and Portfolio

**Vitor Fabossi**

Data Science Student at FIAP

[GitHub Profile](https://github.com/vitorfabossi)

---

<p align="center">
  Turning data into insights for better decision-making.
</p>
