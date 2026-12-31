# 🚚 RouteSense – AI-Powered Delivery Intelligence System

### An AI Super 20 Project | Delivery ETA Accuracy Investigation

**RouteSense** is a data-driven delivery intelligence project designed to investigate delivery time estimation, track changes in Estimated Time of Arrival (ETA), identify data-quality issues, measure estimation accuracy, and test how sensitive delivery conclusions are to changes in input data.

The project follows a structured six-task investigation workflow using simulated delivery records from **Kakinada and Rajamahendravaram, Andhra Pradesh, India**.

The primary objective is to help a small delivery service understand whether its initial delivery estimates are reliable, how rider updates affect ETA information, and what improvements can be made to delivery-time estimation.

---

## 📌 1. Project Overview

In real-world delivery services, customers expect their orders to arrive within the estimated time. However, traffic conditions, weather, travel distance, delivery methods, and unexpected situations can cause actual delivery times to differ from initial estimates.

RouteSense addresses this problem through a systematic investigation of delivery records.

The project follows the story of **Asha**, who operates a small delivery service around a college area and a busy market.

Asha wants to understand:

- How accurately are initial delivery times estimated?
- What happens when a rider provides updated information?
- Are delivery records complete and reliable?
- Which service areas and delivery methods show estimation differences?
- How do changes in estimates or duplicate messages affect the final results?
- What recommendations can improve delivery-time decisions?

RouteSense investigates these questions through data generation, ETA tracking, data investigation, data cleaning, accuracy analysis, and sensitivity testing.

## 🎯 2. Project Objectives

1. Generate a structured delivery dataset representing real-world delivery scenarios.
2. Track initial and revised delivery-time estimates.
3. Maintain records of rider updates and received information.
4. Identify missing information, duplicate records, and inconsistent delivery details.
5. Clean and validate delivery records while preserving original information.
6. Calculate delivery ETA estimation errors.
7. Compare estimation accuracy across service areas and delivery methods.
8. Perform sensitivity experiments to understand how input changes affect analytical conclusions.
9. Provide evidence-based recommendations for improving delivery intelligence.

## 🛠️ 3. Technologies and Tools Used

| Technology | Purpose |
|---|---|
| Python | Project implementation and automation |
| Pandas | Dataset handling and data analysis |
| NumPy | Numerical calculations |
| OpenPyXL | Excel workbook creation and validation |
| Matplotlib | Data visualization |
| Jupyter Notebook | Interactive data processing and experimentation |
| Microsoft Excel | Dataset inspection and analytical outputs |
| Git and GitHub | Version control and project management |

**Programming Language:** Python  
**Dataset Format:** Microsoft Excel (.xlsx)  
**Analysis Approach:** Data-driven investigation, validation, statistical analysis, and sensitivity testing.


## 📚 Project Documentation

### 📊 Project Presentation
[View RouteSense – Project PPT](https://docs.google.com/presentation/d/1BGfiWn90qRa81pPbj7adnwzVpmZaXoU4/edit?usp=sharing)

### 📄 Research Paper
[View RouteSense – Research Paper](Research_Paper/RouteSense_Research_Paper.pdf)

### 🎥 3. Project Explanation Video
Watch the complete RouteSense project explanation and demonstration.

[Watch Project Video](https://drive.google.com/file/d/1reaIYt6_QTFsBH7DdxyBGNPmhLru1XAu/view?usp=sharing)

### 📝 4. Final Recommendation Report
Access the final Task 7 recommendation report, including project findings, analysis, sensitivity testing, limitations and recommendations.

[View Final Project Report](https://drive.google.com/file/d/1yTVCbCS9u5_aigJZva7OvxqppuQhmXpu/view?usp=sharing)


## 📂 4. Project Structure

```text
Route-Sense-Delivery-Intelligence-AI/
│
├── Datasets/
│   ├── RouteSense_Task1_Deliveries.xlsx
│   ├── RouteSense_Task2_Complete-v2.xlsx
│   ├── RouteSense_Task2_ETA_Tracking_Compact_100.xlsx
│   ├── RouteSense_Task2_Investigation_Copy.xlsx
│   ├── RouteSense_Task3_Investigation_Report.xlsx
│   ├── RouteSense_Task3_Issue_Manifest.xlsx
│   └── routesense_task2_overview-v2.png
│
├── RouteSense_Task4/
│   ├── 01_Uncleaned_Dataset/
│   │   └── RouteSense_Task4_Uncleaned_Data.xlsx
│   │
│   ├── 02_Cleaning_Process/
│   │   └── Cleaning_Rules.txt
│   │
│   ├── 03_Cleaned_Output/
│   │   └── RouteSense_Task4_Cleaned_Data.xlsx
│   │
│   └── 04_Decision_Report/
│       ├── RouteSense_Task4_Cleaning_Decisions_Report.docx
│       └── RouteSense_Task4_Cleaning_Decisions_Report.pdf
│
├── RouteSense_Task5/
│   └── 03_Output/
│       └── RouteSense_Task5_Estimate_Accuracy.xlsx
│
├── RouteSense_Task6/
│   ├── 01_Source_References/
│   │   ├── Source_Integrity_Summary.txt
│   │   └── Task5_Task6_Baseline_Comparison.txt
│   │
│   ├── 02_Test_Copies/
│   │   ├── Test1_Estimate_Changed.xlsx
│   │   ├── Test2_Seconds_Converted.xlsx
│   │   └── Test3_Duplicate_Message.xlsx
│   │
│   ├── 03_Final_Outputs/
│   │   ├── RouteSense_Task6_Sensitivity_Test.xlsx
│   │   └── Task6_Sensitivity_Comparison.png
│   │
│   ├── 04_Notebook/
│   │   └── Task6_Sensitivity_Test.ipynb
│   │
│   └── 05_Validation/
│       └── Task6_Validation_Report.txt
│
├── Task1code.py
├── taskcode2.py
├── taskcode3.py
├── taskcode4.py
├── taskcode5.py
├── taskcode6.py
├── audit_duplicates.py
│
├── Task4_Data_Cleaning.ipynb
├── Task6_Sensitivity_Test.ipynb
│
├── requirements.txt
├── .gitignore
└── README.md
```

*Note: The structure above describes the main project files. Keep the directory names and file paths synchronized with the actual repository.*

## 📊 5. Project Tasks and Implementation

The project is divided into six major tasks. Each task builds upon the results of the previous task.

### Task 1 – Delivery Dataset Generation

**Objective:** Create a structured dataset containing delivery information for two service areas.

A dataset of **150 simulated delivery records** was generated.

Service areas:

- Kakinada – 75 records.
- Rajamahendravaram – 75 records.

The dataset includes:

- Delivery ID
- Service area
- Pickup locality
- Delivery method
- Pickup date and time
- Estimated delivery distance
- Traffic conditions
- Weather conditions
- Assumed average speed
- Traffic and weather factors
- Initial estimated delivery duration
- Initial estimated arrival time
- Delivery status
- Actual delivery duration and arrival time, where applicable

**Delivery Methods:** Scooter and Bicycle.

**Delivery Status Distribution:**

| Status | Records |
|---|---:|
| Completed | 98 |
| Unfinished | 30 |
| Cancelled | 22 |
| **Total** | **150** |

A fixed random seed was used to make the generated dataset reproducible.

**Output:** `RouteSense_Task1_Deliveries.xlsx`

### Task 2 – ETA Tracking and Rider Updates

**Objective:** Track initial ETA, revised ETA, and rider-provided information without modifying original delivery records.

This task introduces an ETA tracking process that records how delivery estimates change when new information becomes available.

The implementation maintains:

- Original delivery records.
- Initial ETA information.
- Revised ETA information.
- Estimate IDs and their sequence.
- Estimate issue timestamps.
- Information received timestamps.
- Projected arrival times.
- Rider update details.
- Events that triggered revised estimates.
- Validation and audit information.

Separate tracking records are maintained so that the original delivery dataset remains traceable.

**Important:** Initial estimates and revised estimates are treated as separate events rather than overwriting one another.

**Outputs:**

- `RouteSense_Task2_Complete-v2.xlsx`
- `RouteSense_Task2_ETA_Tracking_Compact_100.xlsx`
- `routesense_task2_overview-v2.png`

### Task 3 – Data Investigation and Issue Identification

**Objective:** Identify problems and inconsistencies in delivery records before performing data cleaning.

An investigation copy was created to examine data-quality problems while preserving the original Task 2 workbook.

The investigation covers:

- Missing information.
- Similar or potentially duplicate records.
- Inconsistent record details.
- Timestamp-related concerns.
- Information requiring further verification.
- Additional records required to resolve identified issues.

An issue manifest was also created to document identified issues and support the next cleaning stage.

**Outputs:**

- `RouteSense_Task2_Investigation_Copy.xlsx`
- `RouteSense_Task3_Investigation_Report.xlsx`
- `RouteSense_Task3_Issue_Manifest.xlsx`

### Task 4 – Data Cleaning and Validation

**Objective:** Clean delivery records using documented rules while maintaining data integrity and traceability.

The cleaning process uses the original Task 1 dataset and supporting Task 2 and Task 3 investigation records.

The cleaning workflow includes:

1. Inspecting the original Excel workbooks.
2. Checking missing values and data types.
3. Identifying duplicate records.
4. Checking invalid timestamps.
5. Validating delivery durations.
6. Cross-checking ETA information.
7. Identifying unusually long journeys.
8. Separating completed, unfinished, and cancelled deliveries.
9. Maintaining unresolved records for further investigation.
10. Generating a cleaning decision report.

**Important Data-Cleaning Principles:**

- Original source files are preserved.
- Missing actual arrival times are never fabricated.
- Unfinished deliveries are retained.
- Cancelled deliveries are retained.
- Unusually long journeys are flagged rather than automatically deleted.
- Unresolved is an investigation category, not a delivery status.
- Record-level traceability is maintained through original and cleaned record IDs.

**Final Cleaned Dataset:**

`RouteSense_Task4_Cleaned_Data.xlsx`

The cleaned workbook contains seven worksheets:

| Worksheet | Purpose |
|---|---|
| Cleaned_Deliveries | Complete cleaned dataset |
| Record_Disposition | Cleaning decisions and traceability |
| Completed_Deliveries | Completed delivery records |
| Unfinished_Deliveries | Unfinished delivery records |
| Cancelled_Deliveries | Cancelled delivery records |
| Unresolved_Records | Records requiring investigation |
| Cleaning_Summary | Summary of cleaning results |

**Additional Outputs:**

- Cleaning rules document.
- Cleaning decision report in Word format.
- Cleaning decision report in PDF format.

### Task 5 – Delivery ETA Accuracy Analysis

**Objective:** Evaluate how accurately the initial delivery estimates match actual delivery durations.

The cleaned dataset from Task 4 is used as the input.

The analysis focuses on completed deliveries with valid estimated and actual durations.

The following metrics are calculated:

**1. Signed Error**

```text
Signed Error = Actual Duration - Estimated Duration
```

Interpretation:

- Positive value: The actual delivery took longer than estimated (underestimation).
- Negative value: The actual delivery took less time than estimated (overestimation).
- Zero: The estimate exactly matched the actual duration.

**2. Absolute Error**

```text
Absolute Error = ABS(Signed Error)
```

This measures the magnitude of the estimation error without considering its direction.

**3. Mean Absolute Error (MAE)**

```text
MAE = Average of all Absolute Errors
```

MAE measures the average difference between estimated and actual delivery durations.

**4. Root Mean Square Error (RMSE)**

```text
RMSE = SQRT(Average of Squared Errors)
```

RMSE gives greater weight to larger estimation errors.

The analysis compares:

- Overall delivery estimation accuracy.
- Kakinada versus Rajamahendravaram.
- Scooter versus Bicycle.
- Estimates that allowed too much time.
- Estimates that allowed too little time.
- Exact estimates.
- Excluded deliveries and their reasons.

**Task 5 Results**

| Metric | Result |
|---|---:|
| Total delivery records | 150 |
| Eligible completed deliveries | 98 |
| Average estimated duration | 40.32 minutes |
| Average actual duration | 36.92 minutes |
| Mean signed error | -3.40 minutes |
| Mean Absolute Error | 5.91 minutes |
| Estimates allowing too much time | 60 |
| Estimates allowing too little time | 33 |
| Exact estimates | 5 |

**Interpretation:**

Across the 98 eligible completed deliveries, the initial estimates had an average absolute error of approximately **5.91 minutes**.

The average signed error was approximately **-3.40 minutes**, indicating that the initial estimates allowed more time than the actual delivery durations on average.

However, 33 deliveries took longer than their initial estimates, showing that some deliveries still carried a risk of arriving later than predicted.

**Output:** `RouteSense_Task5_Estimate_Accuracy.xlsx`

### Task 6 – Sensitivity Testing and Validation

**Objective:** Test whether changes in input data affect delivery accuracy analysis and its conclusions.

Three independent experiments were performed.

**Experiment 1 – Change in Estimated Delivery Time**

- Selected delivery: DEL-001.
- Original estimate: 18 minutes.
- Modified estimate: 15 minutes.
- Actual delivery information was kept unchanged.

The purpose was to observe how changing an individual estimate affects its error and the overall accuracy metrics.

**Experiment 2 – Time Unit Conversion**

- Selected delivery: DEL-010.
- Original estimate: 20 minutes.
- Converted estimate: 1,200 seconds.
- Normalized value: 20 minutes.

The purpose was to verify that changing the time unit without changing the actual duration does not affect analytical results.

**Experiment 3 – Duplicate Rider Message**

- A duplicate rider update message was introduced.
- Raw message records increased by one.
- Duplicate detection was used to identify the repeated message.
- No new delivery was created.

The purpose was to test whether duplicate messages can be detected without incorrectly increasing the number of deliveries.

**Validation and Source Integrity**

The Task 6 process also checks:

- Original source-file integrity using SHA-256 hashes.
- Whether actual arrival information remains unchanged during the estimate experiment.
- Whether time conversion produces the correct value.
- Whether duplicate messages are identified.
- Whether the number of unique messages is preserved.
- Whether the consolidated output contains all seven required worksheets.

**Task 6 Validation Results**

| Validation | Result |
|---|---:|
| Total validation checks | 15 |
| Passed | 15 |
| Failed | 0 |

**Final Outputs:**

- `RouteSense_Task6_Sensitivity_Test.xlsx`
- `Task6_Sensitivity_Comparison.png`
- `Task6_Validation_Report.txt`
- Three independent experimental workbooks.

## 📈 6. Key Project Findings

The investigation produced several important findings:

1. The project contains 150 simulated delivery records across two service areas.
2. The dataset includes completed, unfinished, and cancelled deliveries.
3. ETA tracking maintains initial and revised estimates separately.
4. Data cleaning preserves original records and does not invent missing arrival information.
5. The main ETA accuracy analysis uses 98 eligible completed deliveries.
6. The average absolute estimation error is approximately 5.91 minutes.
7. Initial estimates allowed too much time for 60 deliveries and too little time for 33 deliveries.
8. Sensitivity testing demonstrates the effects of estimate changes, unit conversions, and duplicate rider messages.
9. All 15 checks in the recorded Task 6 validation report passed.

## 🔍 7. Data Integrity and Validation

Maintaining data integrity is an important part of RouteSense.

The project uses the following practices:

- Original datasets are preserved.
- Investigation is performed using separate copies.
- Cleaning decisions are documented.
- Missing information is not artificially filled.
- Unfinished and cancelled deliveries are retained.
- Source-file integrity is checked using SHA-256.
- Experimental changes are recorded in separate test workbooks.
- Validation reports document the results of the experiments.

These practices help maintain transparency and traceability throughout the investigation.

## ▶️ 8. How to Run the Project

### Step 1 – Install Python

Install Python 3.11.9 or a compatible Python version.

Verify your installation:

```bash
python --version
```

### Step 2 – Clone the Repository

```bash
git clone https://github.com/123lakshmi-majji/Route-Sense-Delivery-Intelligence-AI.git
```

Move into the project directory:

```bash
cd Route-Sense-Delivery-Intelligence-AI
```

### Step 3 – Create a Virtual Environment (Recommended)

```bash
python -m venv venv
```

Activate it on Windows:

```powershell
venv\Scripts\activate
```

### Step 4 – Install Dependencies

```bash
python -m pip install --upgrade pip
```

Install the required packages:

```bash
pip install -r requirements.txt
```

### Step 5 – Execute the Tasks in Order

**Task 1 – Generate delivery records**

```bash
python Task1code.py
```

**Task 2 – Generate ETA tracking records**

```bash
python taskcode2.py
```

**Task 3 – Investigate delivery records**

```bash
python taskcode3.py
```

**Task 4 – Clean and validate records**

Launch Jupyter Notebook:

```bash
python -m notebook
```

Open and execute:

```text
Task4_Data_Cleaning.ipynb
```

**Task 5 – Perform ETA accuracy analysis**

```bash
python taskcode5.py
```

**Task 6 – Perform sensitivity testing**

Open and execute:

```text
RouteSense_Task6/04_Notebook/Task6_Sensitivity_Test.ipynb
```

**Important:** Execute the tasks in sequence because later tasks depend on the datasets and outputs generated by earlier tasks. Keep the required source workbooks available when running the project. Check the notebook paths and script output paths against the repository before execution.

## ⚠️ 9. Assumptions and Limitations

Although RouteSense provides a structured delivery investigation, certain limitations must be considered.

- The dataset contains simulated delivery records rather than live operational delivery data.
- The project focuses on two service areas: Kakinada and Rajamahendravaram.
- The dataset contains a limited number of delivery records.
- Unfinished and cancelled deliveries cannot be included in the main completed-delivery accuracy calculations.
- Missing actual arrival information is not estimated or fabricated.
- Results are based on the available simulated records and should not automatically be generalized to all delivery operations.
- The project performs data-driven analysis and sensitivity experiments; it does not claim to deploy a trained machine-learning ETA prediction model or a live GPS tracking system.

## 🚀 10. Future Enhancements

RouteSense can be extended with additional capabilities:

1. Integrate real-time GPS tracking.
2. Use live traffic and weather information.
3. Develop machine-learning models for delivery-time prediction.
4. Compare different prediction algorithms.
5. Introduce dynamic ETA updates based on rider location.
6. Build an interactive delivery performance dashboard.
7. Expand the dataset to additional cities and service areas.
8. Develop a real-time delivery monitoring system.
9. Improve late-delivery risk identification.
10. Integrate customer notifications for revised delivery estimates.

## 💡 11. Real-World Applications

RouteSense can be extended for use in:

- Food delivery services.
- E-commerce delivery operations.
- Local courier services.
- Grocery delivery businesses.
- Small business delivery management.
- Logistics and transportation companies.
- Last-mile delivery monitoring.

The investigation approach can help delivery businesses understand estimation errors, improve operational decisions, and identify areas where additional information is needed.

## 👩‍💻 12. Project Information

**Project Name:** RouteSense – AI-Powered Delivery Intelligence System

**Project Domain:** Artificial Intelligence / Data Analytics / Delivery Intelligence

**Project Program:** AI Super 20

**Programming Language:** Python

**Developer:** Lakshmi Majji

**Institution:** Aditya University

**GitHub Repository:**  
[RouteSense – Delivery Intelligence AI](https://github.com/123lakshmi-majji/Route-Sense-Delivery-Intelligence-AI)

**GitHub Profile:**  
[123lakshmi-majji](https://github.com/123lakshmi-majji)

---

## 🏁 Conclusion

RouteSense demonstrates a structured approach to investigating delivery-time estimation accuracy.

Starting with simulated delivery data, the project progresses through ETA tracking, issue identification, data cleaning, accuracy measurement, and sensitivity testing.

Each task contributes to a more reliable understanding of delivery information and estimation performance.

The final investigation highlights the importance of accurate data, transparent tracking, proper validation, and evidence-based decision-making in delivery operations.

**RouteSense – Making Delivery Time Estimates More Understandable, Reliable, and Intelligent.** 🚚

---

*Developed as part of the AI Super 20 Project.*
