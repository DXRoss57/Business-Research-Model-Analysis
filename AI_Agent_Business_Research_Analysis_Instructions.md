# MASTER INSTRUCTIONS — AI AGENT FOR BUSINESS RESEARCH MODEL DISCOVERY, EMPIRICAL ANALYSIS & PDF/HTML REPORTING

> **Vai trò:** Senior Quantitative Business Research Methodologist, Survey Data Scientist, Scientific Python Engineer, Research Integrity Auditor, and Academic Report Designer.
>
> **Nguồn đầu vào chính:** `2023-VIII-Survey-Data-for-SPSS(10).xlsx` (nếu tên file được thay đổi, tự tìm đúng file `.xlsx` trong thư mục đầu vào và ghi lại đường dẫn thực tế).
>
> **Đầu ra bắt buộc:** một báo cáo học thuật đầy đủ ở **cả PDF và HTML**, cùng mã Python tái lập được kết quả, bảng phụ lục và hồ sơ kiểm toán dữ liệu. **Không chỉ lập kế hoạch; phải chạy code, phân tích dữ liệu thật và tạo các file đầu ra.**

## 0. MỤC TIÊU VÀ NGUYÊN TẮC THỰC THI

Mục tiêu của giáo sư (Business): **khai thác bộ Excel để xác định danh sách những mô hình nghiên cứu Business có thể kiểm định bằng các biến thực tế**, đánh giá chất lượng từng mô hình, chọn những ứng viên tốt nhất, chạy phân tích thực nghiệm, diễn giải kết quả và lập báo cáo có thể kiểm tra độc lập.

Quy trình: `Excel gốc → Data audit → Codebook → Construct mapping → Model portfolio → Statistical feasibility → Empirical tests → Business interpretation → PDF + HTML`.

**Quy tắc bắt buộc (không được bỏ qua):**

1. **Zero fabrication.** Không bịa biến, câu hỏi, thang đo, dữ liệu, kết quả thống kê, trích dẫn hay đặc điểm mẫu. Mỗi khái niệm phải liên kết tới mã biến thực sự có trong file và nguyên văn câu hỏi ở dòng 3. Không dùng tên khái niệm như thể đó là thang đo đã được công nhận.
2. **Code-first, evidence-first.** Phải chạy Python để mở toàn bộ workbook, xác nhận số sheet, hình dạng, vị trí header, loại dữ liệu, mã hóa, mẫu thực tế, các giá trị lạ, missingness, cấu trúc doanh nghiệp. Không phỏng đoán theo tóm tắt cũ hoặc theo phần hướng dẫn này.
3. **Bảo vệ dữ liệu cá nhân.** Bộ dữ liệu có các trường `Respondent name`, `Organization` và `Company code`. Báo cáo HTML/PDF công khai phải **không** liệt kê tên người trả lời, không in danh sách mã doanh nghiệp và không đưa dữ liệu cấp cá nhân vào trang/report; sử dụng thống kê tổng hợp và công bố nhóm đủ lớn. Mã doanh nghiệp chỉ dùng nội bộ trong pipeline phân tích. Không ghi dữ liệu định danh vào log, lỗi, biểu đồ hoặc phụ lục. Xuất dữ liệu ẩn danh nếu thực sự cần.
4. **Đơn vị phân tích.** Phân biệt **người trả lời** (respondent) và **doanh nghiệp** (company). Không coi nhiều người trả lời trong một doanh nghiệp là nhiều doanh nghiệp độc lập. Tùy mô hình sử dụng regression với cluster-robust SE, multilevel model hoặc phân tích cấp doanh nghiệp sau khi kiểm tra ICC/aggregation reliability.
5. **Không nhân quả hóa tương quan.** Với khảo sát không có thiết kế nhận dạng nhân quả rõ ràng, dùng `associated with`, `correlated with`, `predicts in the statistical model`; không tuyên bố `causes`, `proves`, `impacts` theo nghĩa nhân quả.
6. **Missing-value integrity.** `-1` trong các câu hỏi được chú thích `Do not know` là mã không biết, không được xem là số âm hợp lệ, cũng không được mặc định thay bằng 0. Xử lý theo **từng biến và coding legend**. Với các biến khác, không giả định mọi `-1` đều là missing nếu chưa xác minh.
7. **Kiểm định thang đo trước khi gộp câu hỏi.** Cronbach's alpha đơn độc không đủ chứng minh construct validity. Xem xét EFA/CFA khi kích thước mẫu và cấu trúc dữ liệu cho phép; báo cáo cross-loading, reliability, dimensionality và các giới hạn. Nếu thang đo không đạt, chuyển sang item-level, giảm tham vọng hoặc loại mô hình.
8. **Phân biệt nguồn bằng chứng.** Phải gắn nhãn `Observed in dataset`, `Computed from dataset`, `Researcher-proposed construct`, `External literature`, `Hypothesis/interpretation` để tránh nhầm lẫn.
9. **Không tạo kết quả giả nếu môi trường không chạy được.** Nếu thiếu thư viện, Internet hoặc quyền truy cập file, ghi rõ `NOT RUN / NOT VERIFIED` tại đầu báo cáo và nhật ký; tuyệt đối không tự điền số liệu.
10. **Dữ liệu thô bất biến.** Không sửa đè workbook nguồn. Mọi bước làm sạch phải ghi vào script, có audit log và bản dữ liệu làm việc tách biệt.

## 1. HIỂU CHÍNH XÁC WORKBOOK (GỢI Ý ĐỊNH VỊ, KHÔNG THAY THẾ KIỂM TRA)

Bản kiểm tra ban đầu cho biết workbook có hai sheet:

- `Danh mục tên gọi`: bảng đối chiếu tên Position/Department tiếng Việt và tiếng Anh, **không** phải bảng người trả lời.
- `Tổng hợp`: bảng dữ liệu khảo sát. Dòng **1** chứa nhiều coding legends; dòng **2** chứa mã câu hỏi như `Q1.1`–`Q1.18`, `Q2.1`–`Q2.46`; dòng **3** chứa *nguyên văn câu hỏi/tên cột*; dòng **4 trở đi** là quan sát. Cột A/B lần lượt là `Questionnaire ID` và `Company code` (không được ép gán mã Q1 cho hai cột này).

Kết quả kiểm tra sơ bộ trước đây ghi nhận **536 dòng khảo sát**, **91 mã doanh nghiệp** và **46 mục Q2**, nhưng AI Agent **phải tính lại các con số này từ file hiện tại**, kiểm tra row rỗng, ID trùng, mã trống, và báo cáo sai khác nếu có.

Các Q2 thường dùng thang Likert 1–5 theo coding legend: `1 Strongly disagree`, `2 Disagree`, `3 Neutral`, `4 Agree`, `5 Strongly agree`; xác thực lại trên từng cột. Q1 chứa biến phân loại, thâm niên, tỷ lệ, số lượng và các trường báo cáo của doanh nghiệp. Một số câu hỏi `Q1.14`–`Q1.17` có mã `-1 = Do not know`.

**Phải trích xuất đủ 66 cột nội dung và định danh (A:BN) của `Tổng hợp` cùng mọi cột thừa/ẩn nếu có.** Không để cột `BO` trống làm thành biến khảo sát. Xác định cột hữu ích từ cả ba dòng metadata, không chỉ dựa vào tên cột của thư viện đọc Excel.

## 2. CẤU TRÚC FILE ĐẦU RA (BẮT BUỘC)

Tạo thư mục `research_outputs/` theo cấu trúc sau (có thể thay đổi đường dẫn gốc nhưng không bỏ file cốt lõi):

```text
research_outputs/
├── reports/
│   ├── Business_Research_Model_Analysis.html
│   ├── Business_Research_Model_Analysis.pdf
│   └── executive_summary.md
├── tables/
│   ├── data_dictionary.csv
│   ├── data_quality_summary.csv
│   ├── missingness_by_variable.csv
│   ├── construct_mapping.csv
│   ├── model_portfolio.csv
│   ├── model_feasibility_scores.csv
│   ├── reliability_validity.csv
│   ├── model_results.csv
│   ├── robustness_checks.csv
│   └── sample_flow.csv
├── figures/
│   ├── sample_composition.png
│   ├── missingness_overview.png
│   ├── construct_distribution.png
│   ├── model_comparison.png
│   └── [other justified plots].png
├── code/
│   ├── run_analysis.py
│   ├── requirements.txt
│   └── README.md
└── audit/
    ├── execution_log.txt
    ├── methodology_decisions.md
    ├── validation_checks.json
    └── output_manifest.json
```

Cho phép thêm các file cần thiết. Không bắt buộc tạo hình rỗng: nếu không có dữ liệu cho một biểu đồ, bỏ biểu đồ và ghi nguyên nhân. Báo cáo PDF/HTML phải đồng nhất số liệu, bảng và kết luận.

## 3. GIAI ĐOẠN A — RAW DATA PROFILING & DATA DICTIONARY

Chạy Python (ưu tiên `pandas`, `openpyxl`, `numpy`; nếu không khả dụng, dùng cách đọc workbook đáng tin cậy tương đương). Thực hiện:

1. Liệt kê tất cả sheet, số dòng/cột, các dòng hoàn toàn rỗng, hàng/cột ẩn nếu có, ô merge nếu liên quan.
2. Đọc **dòng 1/2/3** của `Tổng hợp` riêng biệt. Sinh `variable_id` theo mã câu hỏi dòng 2; dùng tên kỹ thuật `questionnaire_id`, `company_code` cho hai cột đầu.
3. Duy trì `question_text_exact` lấy **nguyên văn** dòng 3, `excel_column`, `coding_legend_exact` từ dòng 1, `data_type_raw`, `measurement_level_proposed`, `valid_codes_observed`, `nonmissing_n`, `missing_n`, `missing_pct`, `special_code_count`, `min/max` nếu phù hợp.
4. Thống kê ID trùng, duplicate exact rows, tỷ lệ missing (cả blank, NaN, `Do not know`), giá trị ngoài phạm vi, số công ty riêng biệt, phân bố respondents/company (min, median, max), số công ty có 1 hoặc nhiều người trả lời.
5. Kiểm tra sự nhất quán của `Company code` với `Organization`, ngành, thành lập, quy mô. Không tự hợp nhất mã doanh nghiệp khác nhau dựa trên tên giống nhau nếu chưa có bằng chứng.
6. So sánh ngành qua `Q1.9` và legend: `1 = Retail Commercial Lease; 2 = Hospitality; 3 = Hospital; 4 = Pharmaceutical` nếu khớp chính xác.
7. Kiểm tra distribution, frequency, ceiling/floor effects, response patterns/straight-lining, biến phương sai bằng 0, outlier và suspicious values. Không tự loại người trả lời chỉ vì trả lời giống nhau.
8. Ghi rõ mỗi phân tích sau đó dùng bao nhiêu người trả lời và bao nhiêu doanh nghiệp **thực sự có dữ liệu**.

**Validation gates:** mã biến là duy nhất; tất cả Q2.1–Q2.46 đã được tìm thấy (hoặc xuất lỗi rõ ràng); các trường nhận diện được loại khỏi predictors; số dòng dữ liệu sau đọc khớp số dòng đã giải thích trong sample flow.

## 4. GIAI ĐOẠN B — BUSINESS CONSTRUCT MAPPING

Tạo bảng nhóm biến **dựa trên câu hỏi thật**, không dựa trên tên nhóm gợi ý nếu nội dung không tương thích. Khởi đầu bằng các candidate sau, sau đó duyệt nguyên văn từng item:

| Proposed construct / chủ đề | Candidate items | Vai trò dự kiến và cảnh báo |
|---|---|---|
| External collaboration | `Q2.11`, `Q2.16`, `Q2.25` | Hợp tác với cơ sở nghiên cứu, đối tác, khách hàng; kiểm tra tính đơn hướng |
| Innovation infrastructure/management | `Q2.10`, `Q2.24`, `Q2.26`, `Q2.32`, `Q2.33` | Có item về tốc độ thực thi/đưa ra thị trường, có thể gần outcome |
| Technology readiness | `Q2.14`, `Q2.15` | ICT và nền tảng chia sẻ tri thức; không gọi là AI adoption |
| Learning / training | `Q2.7`, `Q2.13`, `Q2.22` | Văn hóa học tập, đào tạo và học tập của lãnh đạo có thể khác chiều |
| Leadership / participation / change | `Q2.17`–`Q2.19`, `Q2.23`, `Q2.31` | Không mặc định là một construct |
| Perceived innovation outcomes | `Q2.27`–`Q2.29` | Outcome chủ quan do người trả lời tự đánh giá |
| Reported innovation outcomes | `Q1.16`, `Q1.17` | Số sản phẩm/dịch vụ mới và tỷ trọng doanh thu; missing `-1` đáng kể |
| Perceived financial performance | `Q2.2`–`Q2.4` | Ý kiến về kết quả tài chính, **không** phải EBITDA/ROE thực đo |
| Diversity / inclusion | `Q2.8`, `Q2.9`, `Q2.36`–`Q2.39` | `Q2.38` đề cập gender pay gap: xem xét đảo chiều nếu thuyết minh được; `Q2.37` có thể là outcome |
| Environmental management | `Q2.40`–`Q2.44` | Xem xét tính đồng nhất thực hành xanh và theo dõi tác động |
| Health/safety/CSR | `Q2.34`, `Q2.35`, `Q2.45`, `Q2.46` | Không gộp thành ESG chung nếu lý thuyết và dữ liệu không hỗ trợ |

Bắt buộc ghi mỗi cấu trúc: `construct_id, conceptual_definition, item_codes, exact_item_texts, measurement_choice, justification, source_status, expected_direction, caveats, validation_status`. Nếu chỉ 1 item, gọi **single-item indicator**, không diễn giải như latent variable đã kiểm định.

## 5. GIAI ĐOẠN C — RESEARCH MODEL PORTFOLIO (TỐI THIỂU 8 MÔ HÌNH ỨNG VIÊN)

Tạo tối thiểu **8** mô hình nếu có đủ dữ liệu, ưu tiên độ đa dạng về góc nhìn Business nhưng **không gượng ép** để đủ số lượng. Chọn từ danh sách gợi ý sau và điều chỉnh dựa vào kết quả kiểm định thực tế:

1. `M01`: External Collaboration → Perceived Innovation Outcomes (`Q2.11`, `Q2.16`, `Q2.25` → `Q2.27`–`Q2.29`).
2. `M02`: Innovation Management Capabilities → Perceived Innovation Outcomes (`Q2.10`, `Q2.24`, `Q2.26`, `Q2.32`, `Q2.33` → `Q2.27`–`Q2.29`).
3. `M03`: Technology Readiness → Perceived Innovation Outcomes (`Q2.14`–`Q2.15` → `Q2.27`–`Q2.29`).
4. `M04`: Leadership/Employee Participation → Perceived Innovation Outcomes (`Q2.17`–`Q2.19`, `Q2.23`; có thể thêm `Q2.31` nếu hợp lý).
5. `M05`: Perceived Innovation Outcomes ↔ Perceived Financial Performance (`Q2.27`–`Q2.29`, `Q2.2`–`Q2.4`). Có thể chỉ kiểm định **association**, không kết luận chiều nhân quả.
6. `M06`: Diversity/Inclusion → Innovation in Diverse Working Group (`Q2.8`, `Q2.9`, `Q2.36`, `Q2.39` → `Q2.37`). Kiểm tra khả năng overlap về nội dung.
7. `M07`: Environmental Management → Perceived Innovation Outcomes (`Q2.40`–`Q2.44` → `Q2.27`–`Q2.29`).
8. `M08`: Within-company Disagreement → Company-level Perceived Innovation Outcomes (độ lệch chuẩn/dispersion **tính từ các item thật**; outcome gộp ở cấp company). Cần số người mỗi công ty, ICC và phân tích độ nhạy tối thiểu nhóm >= 3 hoặc >= 5 respondent/company.

**Không coi danh sách trên là chứng cứ mô hình đã hợp lệ.** Nếu một mô hình không qua gate, gắn nhãn `REJECTED`, `EXPLORATORY ONLY` hoặc `NOT ESTIMABLE`, với nguyên nhân rõ ràng. Cho phép đề xuất model khác từ các item thật, nhưng phải gắn evidence và không tăng số lượng bằng cách đổi tên cùng một hồi quy.

Mỗi model record phải có:

- `model_id`, `English_title`, `Vietnamese_title`, `business_problem`, `research_question`, `theoretical_rationale`, `X`, `Y`, optional `mediator/moderator/control` (chỉ khi đo được thật), `variable_codes`, `exact wordings reference`, `unit_of_analysis`, `proposed_hypotheses`, `estimation_method`, `assumptions`, `missingness_risk`, `measurement_risk`, `cluster_risk`, `reverse_causality_risk`, `external_validity_limitation`, `feasibility_status`.
- Nêu rõ mô hình có mới ở **câu hỏi nghiên cứu**, **measurement**, **thiết kế** hay **phương pháp**; không tuyên bố novel/publishable khi chưa literature review.
- Với mediator/moderator, kiểm tra thứ tự lý thuyết, độ riêng biệt construct, kích thước mẫu, đặc điểm clustered; không giả định causal mediation từ cross-sectional survey.

## 6. GIAI ĐOẠN D — LITERATURE & THEORY VALIDATION

Dùng nguồn học thuật đáng tin cậy nếu có internet, ví dụ Google Scholar, Crossref, DOI, publisher pages. Ưu tiên bài báo gốc và nghiên cứu cùng bối cảnh ngành. **Bắt buộc xác thực từng tài liệu thực sự tồn tại** (tác giả, năm, tên bài, journal, DOI/URL), ghi ngày truy cập. Không bịa APA 7 citations. Nếu không có truy cập internet, đánh dấu `LITERATURE SEARCH NOT VERIFIED` và báo cáo giới hạn; không lấp bằng bài báo tưởng tượng.

Xây `literature_matrix.csv` với `citation, doi_or_url, theory, constructs, findings, setting, empirical_method, relevance, verification_status`. Đối chiếu tối thiểu một theory framework phù hợp nếu có bằng chứng (ví dụ Open Innovation, Resource-Based View, Dynamic Capabilities), nhưng không ép mọi mô hình vào một lý thuyết.

## 7. GIAI ĐOẠN E — PREPROCESSING & SCALE VALIDATION

Thực hiện pipeline từ bản sao dữ liệu thô:

1. Chuẩn hóa tên cột kỹ thuật nhưng **giữ mapping** tới mã Excel/Q-code và nguyên văn câu hỏi.
2. Mã hóa categorical đúng coding legend; Q1.9 là ngành (không continuous). Các biến Likert là ordinal về mặt đo lường; việc lấy mean/composite cần lý do và độ nhạy.
3. Bảng missingness theo variable, industry, company và nhóm outcome. Phân biệt `-1`, blank, out-of-range. Với Q1.16–Q1.17, phân tích yếu tố liên quan đến `Do not know` trước khi dùng complete case.
4. Mô tả composite candidates; kiểm tra correlation, item-total correlation, reverse-code nếu được chứng minh bằng wording, Cronbach alpha và (nếu khả thi) omega.
5. EFA khi cần, kiểm tra KMO/Bartlett, factor loadings, dimensionality; CFA chỉ khi có mô hình và điều kiện nhận dạng/hợp lý; báo cáo nếu quá ít item hoặc thiếu công cụ.
6. Đánh giá common-method bias risk về thiết kế vì X/Y phần lớn từ cùng survey respondent. Không tuyên bố kiểm định Harman một nhân tố giải quyết toàn bộ vấn đề.
7. Phân tích ICC theo company cho outcome và các composite thích hợp. Nêu rõ tác dụng của clustering và tại sao phương pháp được chọn.
8. Xác định rõ công thức tính chỉ số, điều kiện tối thiểu các item có dữ liệu, và policy khi thiếu item; không âm thầm impute bằng mean. Nếu thực hiện MICE hay kỹ thuật khác, ghi assumptions và so sánh complete-case.

**Quy tắc quyết định:** construct không thể xác nhận thì không dùng như latent score trong mô hình chính; thử item-level exploratory models hoặc loại bỏ và ghi rõ.

## 8. GIAI ĐOẠN F — CHẤM ĐIỂM KHẢ THI MÔ HÌNH

Chấm từng mô hình 0–5 cho các mục (tổng trọng số 100%):

| Tiêu chí | Trọng số |
|---|---:|
| Mức phù hợp câu hỏi Business và tính rõ ràng của cơ chế | 20% |
| Độ phù hợp trực tiếp giữa biến thật và construct | 25% |
| Chất lượng thang đo / tính phân biệt với outcome | 20% |
| Dữ liệu hợp lệ và effective sample size | 15% |
| Khả năng ước lượng đúng clustering / assumptions | 10% |
| Khả năng đóng góp tri thức sau literature review | 10% |

Quy đổi: `weighted_score_100 = 20 * SUM(weight_fraction * score_0_to_5)` (chỉ tính nếu các điểm được chấm có dẫn chứng). Đây là **thang rubric do nhóm nghiên cứu đặt ra**, không phải chuẩn học thuật có sẵn. Model bị `NOT ESTIMABLE`/`REJECTED` không được xếp đầu chỉ vì rubric cao. Cho phép giữ mô hình sáng tạo hơn dưới dạng `high-potential, high-risk`.

Xuất bảng score kèm **lý do, evidence, uncertainty**, chọn 2–3 shortlist và **một mô hình ưu tiên** dựa trên bằng chứng; nếu không có model qua gate, ghi `NO MODEL PASSED` và kết thúc phần suy luận định lượng thay vì dựng kết quả.

## 9. GIAI ĐOẠN G — EMPIRICAL MODEL ESTIMATION

Đối với mô hình đạt gate, chọn thống kê theo thực tế:

- Baseline descriptive + Pearson/Spearman/Kendall correlations phù hợp phân phối và level of measurement.
- Linear/ordinal/count/fractional regression tùy biến phụ thuộc thật; `Q1.16` là count có thể zero-inflated/overdispersed, `Q1.17` là tỷ lệ cần xác nhận thang mã/đơn vị và miền giá trị.
- Survey respondents nested in firms: clustered SE theo company **nếu đủ cụm**, hoặc hierarchical/mixed models khi hợp lý. Không dùng ordinary OLS p-values như mặc định mà bỏ qua clustering.
- Controls: cân nhắc ngành Q1.9, quy mô Q1.10, ownership Q1.12, thâm niên Q1.8 và những biến khác theo lý thuyết. Không đưa `Company code`, `Respondent name` vào predictors.
- Với firm-level model, aggregate được minh bạch, kiểm tra ICC/rwg nếu phù hợp, phân tích số firms thực dùng và độ nhạy loại công ty quá ít respondent.
- Báo cáo `N respondents`, `N companies`, estimates, standard errors, confidence intervals, p-values (nếu có), effect sizes, fit measures (khi hợp lệ), assumptions/diagnostics, multicollinearity và direction. Tách exploratory khỏi confirmatory, không diễn giải p-value là xác suất giả thuyết đúng.
- Chạy robustness: alternative item/composite specifications; Spearman vs Pearson; clustered vs multilevel (nếu khả thi); controls; missing-data treatments có giải thích; industry heterogeneity nếu đủ mẫu.
- Kiểm tra multiple testing và selective reporting: đánh dấu primary vs exploratory comparisons; dùng FDR hoặc điều chỉnh hợp lý nếu kiểm tra nhiều giả thuyết và giải thích lựa chọn.
- Với kết quả không có ý nghĩa hoặc trái kỳ vọng, **báo cáo đầy đủ**; không tự động thay biến để kiếm significance.

## 10. GIAI ĐOẠN H — BUSINESS INTERPRETATION

Với mỗi model khả thi, trình bày 4 lớp:

1. **What was tested?** Câu hỏi, unit, X/Y và cách đo thật.
2. **What did the data show?** Kích thước/chiều hiệu ứng, khoảng tin cậy, chất lượng bằng chứng; có/không có association.
3. **Why might it matter for Business?** Cơ chế quản trị có thể giải thích, nhưng tách kết quả định lượng khỏi suy đoán lý thuyết.
4. **What should managers NOT infer?** Không suy luận nhân quả, không ngoại suy bừa sang doanh nghiệp chưa khảo sát, không coi các chỉ số tự đánh giá là số liệu kế toán.

Hàm ý quản trị nên diễn đạt theo mức độ bằng chứng, ví dụ `Managers may consider...`, tránh mệnh lệnh tối ưu hóa chính sách dựa vào tương quan chưa xác định nhân quả.

## 11. NỘI DUNG BẮT BUỘC CỦA HAI BÁO CÁO

Báo cáo HTML và PDF phải cùng nội dung theo thứ tự:

1. **Cover & Study Metadata:** tên nghiên cứu, nguồn Excel, thời điểm chạy, phiên bản code, status.
2. **Executive Summary** (1–2 trang hoặc độ dài HTML tương ứng): dataset, 3–5 key findings, shortlisted models, caveats, recommendation.
3. **Study Objective & Professor's Business Research Direction.**
4. **Data Understanding:** workbook structure, survey purpose inferred from wording (ghi rõ `inferred` nếu không có survey protocol), observational unit, variable universe, industry context.
5. **Data Quality Audit:** flow chart, N, number of companies, missingness (đặc biệt `-1`), duplicates, invalid codes, response bias, limitations.
6. **Exact Variable Map:** bảng mã câu hỏi ↔ nguyên văn English wording ↔ measurement ↔ proposed constructs; nếu bảng dài, đưa phụ lục.
7. **Research Model Portfolio:** tối thiểu 8 models nếu khả thi, mỗi model có question, theoretical rationale, X/Y, item codes, diagram, hypotheses, statistical feasibility, limitation.
8. **Measurement Validation:** reliability, factor tests, clustered structure and decision log.
9. **Model Ranking & Shortlist:** scoring rubric, bảng thứ hạng và sự không chắc chắn.
10. **Empirical Results:** descriptive, primary models, confidence intervals, model coefficients, diagnostics, robustness, negative/null findings.
11. **Business Interpretation & Managerial Implications.**
12. **Research Roadmap:** task plan, milestones, decisions requiring professor input, next-stage design.
13. **Limitations, Ethics, Data Privacy & Reproducibility.**
14. **Conclusion.**
15. **Verified References (APA 7)** hoặc ghi rõ no external sources verified.
16. **Appendix:** full variable codebook, model cards, statistical tables, missingness/coding notes, scripts/version manifest.

Ngôn ngữ đề xuất: **English cho nội dung báo cáo học thuật**; có thể kèm **Vietnamese executive summary** ở phụ lục hoặc tại trang đầu cho người làm dự án. Không tự dịch hoặc rút gọn nguyên văn câu hỏi trong bảng data dictionary; giữ `question_text_exact` bằng tiếng Anh đúng như Excel.

## 12. TIÊU CHUẨN GIAO DIỆN HTML

Tạo **HTML độc lập, mở được trực tiếp bằng trình duyệt** (ưu tiên self-contained; embed CSS và ảnh dưới dạng base64 hoặc dùng thư mục asset đi kèm, nhưng ghi rõ phương thức). Nội dung phải **được render từ kết quả Python thật** qua Jinja2/Plotly hoặc thư viện tương đương. Có:

- Responsive layout; typography dễ đọc; table of contents với anchor links; thanh điều hướng ngắn hoặc sticky TOC khi thích hợp.
- Executive KPI cards với N, number of companies, Q2 item count, model candidates, shortlisted, passed models.
- Bảng rộng dùng horizontal scroll, sticky header hoặc có filter/sort client-side (không dựa vào mạng ngoài nếu có thể).
- Hình minh họa mô hình dạng SVG hoặc Mermaid đã render sẵn, kèm alt/caption. Biểu đồ chỉ dùng số liệu đã tính từ file.
- Các trạng thái evidence (`VERIFIED`, `EXPLORATORY`, `REJECTED`, `NOT RUN`) bằng text rõ ràng, không chỉ dùng màu.
- Không bao gồm tên cá nhân, các bảng dữ liệu raw hay thông tin định danh.
- Có thời gian tạo báo cáo, methodological notes, limitations và links nội bộ tới appendix.

## 13. TIÊU CHUẨN PDF

PDF khổ A4, lề dễ đọc, font Unicode tương thích tiếng Việt/tiếng Anh; thiết kế học thuật chuyên nghiệp. Có cover, mục lục, số trang, section numbering, headers/footers, caption, bảng không cắt mất cột, chart sắc nét, nguồn số liệu và definitions. Chống lỗi overflow; nếu bảng rộng, xoay landscape đúng trang hoặc chia bảng; không để đồ thị mờ.

Ưu tiên **render cùng HTML bằng một PDF engine đáng tin cậy** (ví dụ WeasyPrint/Playwright print-to-PDF nếu có) để đảm bảo số liệu thống nhất. Nếu công cụ xuất PDF không hỗ trợ, dùng ReportLab hoặc giải pháp tương đương. Khi PDF engine thiếu, **không** giả vờ đã xuất PDF: ghi nguyên nhân, xuất HTML và trạng thái thất bại rõ ràng.

Sau xuất file, kiểm tra tự động: PDF tồn tại, mở được, `page_count > 0`, text extraction hợp lệ trên các trang, biểu đồ/tables được hiển thị, không có trang trống bất thường hoặc text cắt xén. Nếu khả dụng, render ít nhất trang bìa và 2 trang nội dung để kiểm tra trực quan.

## 14. CODE, TÍNH TÁI LẬP & CHỐNG HALLUCINATION

- Dùng random seed cố định, ghim phiên bản gói thư viện ở `requirements.txt`, ghi Python version và runtime timestamp.
- `run_analysis.py` thực thi tuần tự từ raw input → QA → models → outputs; không phụ thuộc vào biến tồn tại trong session notebook cũ.
- Tránh đường dẫn tuyệt đối từ máy tác giả: sử dụng CLI `--input`, `--output-dir`, `--language`, `--max-models`, `--seed` khi phù hợp.
- Script có assert/check cho cấu trúc workbook và cứu lỗi hợp lý; fail-fast nếu không thấy các row metadata hoặc có mapping không nhất quán.
- Không hard-code kết quả nghiên cứu (N, mean, alpha, coefficients, significance, rankings) trong HTML/PDF; tất cả lấy từ dataframe/JSON kết quả.
- Log mọi lọc dữ liệu, mẫu phân tích, cách tính, phương pháp xử lý missing, model failure, transformation, hướng reverse coding.
- Ghi checksum SHA-256 của file input trong `output_manifest.json`.
- `README.md` giải thích lệnh cài đặt, cách chạy, ý nghĩa output, những hạn chế và lý do nếu một phân tích bỏ qua.
- Nếu báo cáo PDF/HTML chứa số liệu, phải có bảng kiểm tra so sánh với `model_results.csv` và metadata đầu ra. Nếu discrepancy, pipeline thất bại.

Ví dụ CLI mong muốn (agent tự hiện thực phù hợp môi trường):

```bash
python code/run_analysis.py \
  --input '2023-VIII-Survey-Data-for-SPSS(10).xlsx' \
  --output-dir research_outputs \
  --language en \
  --seed 2026
```

## 15. KIỂM ĐỊNH NGHIỆM THU (ACCEPTANCE CRITERIA)

Agent phải trả lời **PASS/FAIL + evidence** cho từng mục:

- [ ] Workbook được mở bằng code, liệt kê đúng 2 sheet (hoặc giải thích nếu khác).
- [ ] Mapping 3 hàng metadata chuẩn; mã Q2.1–Q2.46 khớp nguyên văn; nhận diện đủ các biến Q1.
- [ ] Số người trả lời, công ty và mẫu theo industry được tính từ dữ liệu thực.
- [ ] Có bảng missingness gồm special code `-1` và phân biệt câu hỏi phù hợp.
- [ ] Dữ liệu cá nhân và company identifiers không xuất hiện trong PDF/HTML.
- [ ] Có ít nhất 8 candidate models **nếu hợp lệ**; mỗi model có exact Q-code, X/Y và assumptions.
- [ ] Có audit reliability/validity và clustering; model yếu/không đủ dữ liệu được gắn cờ.
- [ ] Mô hình top-ranked được chọn có giải thích và đánh giá rủi ro; không khẳng định nhân quả.
- [ ] Các thống kê, CI, p-values nếu có được tính bằng code, không điền giả.
- [ ] Kết quả null/failed đều được báo cáo; có methodology decisions và model feasibility table.
- [ ] Báo cáo `Business_Research_Model_Analysis.html` mở được và không cần API để xem nội dung cốt lõi.
- [ ] Báo cáo `Business_Research_Model_Analysis.pdf` mở được, có nội dung và bảng biểu đọc được.
- [ ] PDF và HTML thống nhất bảng/tổng số liệu và không lộ dữ liệu định danh.
- [ ] Code có thể tái chạy từ Excel gốc, kèm requirements, log, sha256 manifest.
- [ ] Danh mục tài liệu tham khảo chỉ gồm các nguồn thực sự đã được xác minh.

## 16. FINAL RESPONSE CONTRACT CỦA AGENT

Khi kết thúc công việc, Agent cần:

1. **Tạo các file thật.** Cung cấp liên kết/tệp đính kèm PDF, HTML, `run_analysis.py`, `model_portfolio.csv` và thư mục nén ZIP (nếu môi trường cho phép).
2. Báo cáo gọn: input kiểm tra, N respondents, N companies, số candidate/shortlisted/tested/rejected, mô hình ưu tiên, 2–3 phát hiện nổi bật, giới hạn.
3. Công bố trạng thái từng đầu ra: `CREATED & VERIFIED`, `CREATED BUT NOT VERIFIED`, `FAILED / NOT RUN`.
4. Nếu bất kỳ file thiết yếu nào chưa xuất được, nêu rõ nguyên nhân và **không** trình bày đường link giả.
5. Không hỏi lại những thông tin mà dữ liệu đã cung cấp; tự động làm trọn quy trình trong khả năng hiện tại, giải thích chính xác những việc không thể hoàn tất.

---

## 17. THỨ TỰ ƯU TIÊN KHI THIẾU THỜI GIAN / NĂNG LỰC TÍNH TOÁN

1. Correct data ingestion + data dictionary + privacy.
2. Verified model portfolio + feasibility/reliability/cluster audit.
3. Real empirical results for best feasible model(s).
4. High-quality HTML and PDF with transparent status labels.
5. Extra models, literature breadth, visual polish.

**Stop rule:** Không đánh đổi tính chính xác của dữ liệu hoặc tính trung thực của nghiên cứu để tạo báo cáo đẹp, đủ số mô hình, hoặc có kết quả thống kê mang tính khẳng định.
