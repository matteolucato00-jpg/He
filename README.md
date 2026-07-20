# Hedgepoint Business Case: Strategic Hedging for an Arabica Coffee Producer

## 📊 Overview

This repository contains a complete business case presentation for a strategic hedging solution designed for an Arabica coffee producer in Minas Gerais, Brazil. The presentation follows the **Hedgepoint design system** and implements the full framework from their internal training materials.

## 🎯 The Case

**Client:** Arabica coffee producer in Cerrado Mineiro, Minas Gerais  
**Volume:** 50,000 bags (crop 26/27)  
**Delivery Window:** August 2026 - March 2027  
**Objective:** Protect against price declines while preserving upside from potential El Niño-driven rallies

## 📁 Repository Structure

```
Hedgepoint/
├── Strategic_Hedging_Arabica_Coffee_Producer_Hedgepoint.pptx  # Main 15-slide deck
├── assets/                                                    # All chart images
│   ├── payoff_profile.png     # Blended vs unhedged payoff
│   ├── scenario_bars.png      # Scenario analysis
│   ├── elnino.png             # El Niño probability (97%/98%)
│   ├── prob_dist.png          # Market probability distribution
│   ├── vol.png                # Implied vs realized volatility
│   └── price_chart.png        # Technical analysis chart
├── build_deck.py              # PowerPoint generation script
├── make_charts.py             # Chart generation script
├── verify.py                  # Slide verification utility
├── Hedgepoint_Business_Case.pptx      # Original presentation
├── create_pptx.py                     # Original scripts
├── gen_v2.py                          # Original scripts
└── presentation.html                  # HTML version
```

## 🎨 Design System

The presentation implements the **Hedgepoint visual identity**:

- **Primary Color:** Hedgepoint Orange (#E37A1F)
- **Typography:** Hierarchical system with section labels, H0 titles (30pt), and body text
- **Layout:** 16:9 widescreen (13.333" × 7.5") with consistent margins
- **Elements:** Orange top bar, black insight callouts, soft note panels, vertical marker bars, and the Hedgepoint arrow (`»`)

## 🛠️ How to Regenerate

### Prerequisites
```bash
pip install python-pptx matplotlib
```

### 1. Generate Charts
```bash
python3 make_charts.py
```
This creates all payoff and scenario charts in the `assets/` folder.

### 2. Build Presentation
```bash
python3 build_deck.py
```
Generates a new PowerPoint with the updated name and date.

### 3. Verify (Optional)
```bash
python3 verify.py
```
Checks slide dimensions and ensures no content overflows.

## 📊 Key Slides & Analysis

### Slide 12: Payoff Scenarios
- **Blended Hedge Payoff:** Put (50%) + Accumulator with Floor (50%)
- **Mathematical Insight:** Same expected price (~160.6¢/lb) as unhedged, but **40% less outcome volatility**
- **Bearish Scenario (30%):** Floor protects at ~149¢ vs 135¢ unhedged
- **Bullish Scenario (20%):** Captures ~185¢ vs 200¢ unhedged (cost of insurance)

### Slide 5: Market Landscape
- **Bearish Base (60%):** Brazil record crop, rebuilding stocks, producer selling pressure
- **Bullish Tail (40%):** El Niño intensification, Vietnam Robusta risk, Colombian threat
- **Two-Sided Market:** Requires asymmetric protection structure

### Slide 11: Recommended Structure
- **Leg A (25k bags):** Put option with staggered expiries, floor guarantee
- **Leg B (25k bags):** Weekly sell Accumulator with Floor, captures upside
- **Interaction:** Leg A pays when market falls; Leg B pays when it rises

## 🧮 Financial Analysis

| Scenario | Probability | Blended Avg | Unhedged | Delta |
|----------|-------------|-------------|----------|-------|
| Bearish  | 30%         | ~149¢       | 135¢     | +14¢  |
| Base     | 50%         | ~158¢       | 160¢     | -2¢   |
| Bullish  | 20%         | ~185¢       | 200¢     | -15¢  |

**Expected Value:** Blended = 160.7¢, Unhedged = 160.5¢  
**Volatility Reduction:** ~40% less outcome variance

## 🎯 Business Rationale

1. **Cash-Flow Constraint:** Client cannot tolerate margin calls → eliminates futures-only solutions
2. **Two-Sided Market:** Bearish base + bullish tail requires asymmetric protection
3. **Volatility Environment:** Rich implied vol makes blended structure (buy/sell optionality) optimal
4. **Timing:** Price near multi-year support, El Niño window aligns with delivery cycle

## 📈 Charts & Visualizations

All charts were generated programmatically with **matplotlib** using the Hedgepoint palette:

1. **Payoff Profile:** Blended hedge vs unhedged vs short futures
2. **Scenario Bars:** Visual comparison across three market outcomes
3. **El Niño Probability:** NOAA/IRI probability bars (97%/98%)
4. **Volatility Analysis:** Implied vs realized with 1-year median
5. **Technical Chart:** Price action with support zone annotation
6. **Probability Distribution:** Market scenario likelihood

## 🔧 Customization

### Update Candidate Info
Edit line 331 in `build_deck.py`:
```python
[("Candidate: Matteo Lucato", 12, WHITE, False, False)],
[("19 July 2026", 12, WHITE, False, False)],
```

### Modify Hedge Parameters
Edit payoff calculations in `make_charts.py`:
```python
PUT_STRIKE = 152.0      # 5% OTM from 160¢ reference
PUT_PREMIUM = 3.0       # Premium cost
ACC_FLOOR = 140.0       # Accumulator floor
ACC_BASE = 160.0        # Base sell level
ACC_ENH = 176.0         # Enhancement level (~10% above spot)
```

## 📚 References

- Hedgepoint Market Intelligence Q2/Q3 2026 Update
- NOAA/IRI El Niño Probability Forecasts
- ICE Arabica Coffee (KC) Options Chain
- Historical El Niño → Arabica price impact studies
- Brazil 26/27 Crop Forecast (CONAB)

## 👤 Author

**Matteo Lucato**  
Hedgepoint Sales & Trading Internship 2026  
*Presented: 19 July 2026*

## 📄 License

This material is for educational and demonstration purposes only.  
**Confidential - For Discussion Purposes Only**

---

*"The best hedge is not the cheapest one - it is the one the client can actually live with, in every scenario."*