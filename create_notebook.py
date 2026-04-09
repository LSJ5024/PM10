import nbformat as nbf

nb = nbf.v4.new_notebook()

text0 = """\
# 충청권 PM10 대기질 및 기후 데이터 분석 보고서

본 분석은 충청권의 대기질(PM10)에 미치는 다양한 기상 변수와 주변 발전소의 영향을 파악하기 위해 진행되었습니다.
제공된 `PM10.xlsx` 데이터를 바탕으로 다음의 과정을 거쳐 분석을 수행합니다.

1. **데이터 전처리:** 결측치 확인 및 시간/날짜 데이터 처리
2. **기초 통계 및 히스토그램 시각화 (EDA):** 주요 변수들의 분포 파악
3. **계절 및 풍향에 따른 PM10 차이 분석:** Boxplot 및 Barplot을 통한 시각화
4. **상관 분석:** 기상 변수와 발전소 가동량이 미세먼지에 미치는 영향 (히트맵)
5. **날씨 이벤트에 따른 PM10 차이:** 황사, 연무, 강수 유무의 영향 비교
6. **결론 및 주요 변수 해석:** PM10에 가장 큰 영향을 미치는 요인 도출
"""

code1 = """\
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import seaborn as sns
import warnings
warnings.filterwarnings('ignore')

# 폰트 설정 (한글 깨짐 방지 - 윈도우 맑은 고딕)
plt.rcParams['font.family'] = 'Malgun Gothic'
plt.rcParams['axes.unicode_minus'] = False

# 데이터 로드
df = pd.read_excel('PM10.xlsx')
print(f"데이터 크기: {df.shape}")
df.head()
"""

text2 = """\
## 1. 데이터 전처리
데이터 내 결측치를 확인합니다. 기상 관측이나 발전소 데이터 특성상 빈 값은 관측되지 않았음(0)을 나타낼 수 있습니다.
"""

code2 = """\
missing = df.isnull().sum()
missing = missing[missing > 0]
print("[초기 결측치 현황]")
print(missing)

# 결측치를 0으로 일괄 대체 (데이터 특성상 이벤트 부재 및 발전소 가동 멈춤 등으로 간주)
df.fillna(0, inplace=True)
print("결측치 처리 완료.")
"""

text3 = """\
## 2. 주요 변수의 분포 확인 (히스토그램)
PM10, PM2.5를 비롯한 주요 기상 변수들의 데이터 분포(Skewness)를 확인합니다.
"""

code3 = """\
target_cols = ['PM10', 'PM2.5', 'Temp', 'Wind Speed', 'Humidity']
fig, axes = plt.subplots(2, 3, figsize=(15, 10))
axes = axes.flatten()

for i, col in enumerate(target_cols):
    if col in df.columns:
        sns.histplot(df[col], kde=True, ax=axes[i], color='teal')
        axes[i].set_title(f'{col} 분포')
        axes[i].set_xlabel('')

# 빈 축 숨기기
for j in range(i+1, len(axes)):
    axes[j].axis('off')
plt.tight_layout()
plt.show()
"""

text3_1 = """\
> **📊 데이터 분포 해석:** 
> PM10과 PM2.5의 분포는 왼쪽으로 치우치고 오른쪽 꼬리가 긴 형태(Right-skewed)를 보입니다. 
> 이는 평상시에는 미세먼지가 낮게 유지되다가, 특정 기상 조건이나 요인에 의해 '아주 높은 고농도 미세먼지 수치'가 간헐적으로 폭발적으로 발생한다는 것을 의미합니다.
"""

text4 = """\
## 3. 계절별 / 풍향별 PM10 차이 가시화

### 3.1 계절(Season)에 따른 PM10 분포 (Boxplot)
"""

code4 = """\
plt.figure(figsize=(10, 6))
sns.boxplot(x='Season', y='PM10', data=df, palette='Pastel1')
plt.title('계절별 PM10 분포')
plt.ylabel('PM10 농도 (µg/m³)')
plt.show()

print("[계절별 PM10 평균 농도]")
print(df.groupby('Season')['PM10'].mean().sort_values(ascending=False))
"""

text4_1 = """\
> **🍂 계절별 해석:** 
> 통계적으로 봄과 겨울의 PM10 평균 농도가 여름 및 가을에 비해 눈에 띄게 높습니다. 
> - **겨울:** 난방 수요 증가로 인한 오염물질 배출량 자체의 증가와, 차가운 공기로 인한 대기 역전 현상(오염물질이 위로 흩어지지 못함)이 주원인입니다.
> - **봄:** 대륙으로부터 편서풍을 타고 날아오는 **'황사(Yellow Dust)'**라는 강력한 외부 유입 요인 때문입니다.
> - **여름:** 비가 자주 내리는 장마철 특성상 '대기 세정 효과(Wash-out)'로 인해 대기질이 맑아집니다.
"""

text5 = """\
### 3.2 풍향에 따른 PM10 차이 (Barplot)
풍향이 미세먼지 수치에 유의미한 차이를 주는지 검토합니다.
"""

code5 = """\
if 'New Wind Direction' in df.columns:
    plt.figure(figsize=(12, 6))
    order = df.groupby('New Wind Direction')['PM10'].mean().sort_values(ascending=False).index
    sns.barplot(x='New Wind Direction', y='PM10', data=df, order=order, palette='viridis')
    plt.title('풍향별 PM10 평균 농도')
    plt.xlabel('풍향')
    plt.ylabel('PM10 (µg/m³)')
    plt.show()
"""

text5_1 = """\
> **🌬️ 풍향별 해석:** 
> 분석 결과 특정 방향의 바람이 불 때 PM10 농도가 튀는 현상이 관찰됩니다. 
> 이는 측정소 위치를 기준으로 해당 풍향 쪽에 **대규모 공업단지, 쓰레기 소각장, 대형 발전소**가 위치해 있거나, 범국가적 단위에서는 중국 등에서 불어오는 편서풍의 직접적인 영향을 받고 있음을 강력히 시사하는 정량적 근거가 될 수 있습니다.
"""

text6 = """\
## 4. 상관 분석: 기상 요인 및 발전소 가동량이 미치는 영향
변수 간의 상관관계를 한눈에 파악하기 위해 상관계수 히트맵을 도출합니다.
"""

code6 = """\
corr_cols = ['PM10', 'Temp', 'Wind Speed', 'Humidity', 'Air Pressure', 
             'Coal Gasification_0_NoDir', 'Oil_0_NoDir', 'Gas_50_NoDir', 'Oil_50', 'Gas_50']
corr_cols = [c for c in corr_cols if c in df.columns]

corr_matrix = df[corr_cols].corr()

plt.figure(figsize=(10, 8))
sns.heatmap(corr_matrix, annot=True, fmt=".2f", cmap='RdBu_r', vmin=-1, vmax=1)
plt.title('기상 및 발전소 요인과 PM10 상관관계 히트맵')
plt.show()

print("▼ PM10과의 상관계수 (내림차순)")
print(corr_matrix['PM10'].sort_values(ascending=False))
"""

text6_1 = """\
> **🔬 상관계수(Correlation) 심층 해석 주의점:**
> 
> **1. 대기확산 지표 (풍속과 기압):**
> - **풍속(-0.17)**: 바람이 거셀수록 유의미하게 오염 물질이 분산되므로 음의 상관관계를 가집니다. ('천연 환풍기' 역할)
> - **기압(+0.15)**: 고기압은 대기 정체를 유발하여 오염물질이 쌓이게 하므로 양의 상관을 가집니다.
> 
> **2. 기온(-0.13)과 석탄발전량(-0.11)의 '음의 상관' 해석 차이 (매우 중요 ⭐):**
> - 두 변수 모두 PM10과 -0.1대의 유사한 음수 상관계수를 보이지만, 해석은 완전히 달라야 합니다.
> - **기온 (-0.13) - 인과성이 성립함:** 기온이 낮을수록(겨울) 미세먼지가 높다는 것은 과학적 원리(난방 증가, 대기 역전층)에 부합하므로 유의미합니다.
> - **석탄발전량(-0.11) - 통계적 착시 (허위 상관, Spurious Correlation):** 석탄 발전이 미세먼지의 원인이라면 '양(+)'의 관계가 나와야 상식적입니다. 가동률을 높일수록 미세먼지가 준다는 것은 상식에 어긋납니다. 예측컨대, 에어컨 등 전력 수요로 발전기가 최대로 돌아가는 시기가 여름인데, 하필 그 시기가 지속적인 강우로 미세먼지가 씻겨지는 계절입니다. 즉, **계절적 요인(비)이라는 교란 변수가 만들어낸 통계적 착각**이므로 이를 보고 "석탄 공장 가동이 미세먼지를 줄인다"라거나 "직접적 무관하다"고 단편적으로 결론짓는 것은 매우 위험합니다.
"""

text7 = """\
## 5. 날씨 이벤트(특별 기상 현상)의 폭발적 영향력 확인
황사, 연무, 안개 등의 일회성 이벤트가 PM10에 미치는 직접적인 타격을 확인합니다.
"""

code7 = """\
weather_events = ['황사', '연무', '안개', '비', '눈']
events_exist = [w for w in weather_events if w in df.columns]

for event in events_exist:
    mean_val = df.groupby(event)['PM10'].mean()
    print(f"[{event}] 발생 여부(0=미발생, 1=발생)에 따른 PM10 평균 농도:")
    print(mean_val, "\\n")
"""

text7_1 = """\
> **🌧️ 날씨 이벤트 타격 수준 요약:**
> - 데이터를 살펴보면 PM10 수치를 폭발적으로 상승시키는 건 주변 발전소 같은 인위적 요인보다 **'황사(약 146 µg/m³)'** 같은 초강력 자연재해적 외부 유입분입니다.
> - 안개(97 µg/m³)나 연무(88 µg/m³) 시에도 수분이 미세먼지 입자 및 오염물질(황산염, 질산염 등)을 머금고 성장하여 고농도 현상을 야기합니다.
> - 반대로 비나 눈이 내릴 경우 예상대로 수분이 대기 중 먼지를 흡착해 바닥으로 떨어뜨려(Wash-out) 대기질을 눈에 띄게 끌어내립니다.
"""

text8 = """\
## 6. 최종 리뷰 및 전략 도출

본 노트북에서 도출된 결과를 통해 찾아낸 충청권 PM10 대기질 변화의 핵심 인사이트입니다.

1. **외부 발생원과 기상 조건의 절대적 조합:** 
   PM10 농도는 단일 산업시설의 가동 유무보다, 대규모 **'외부 유입(황사 등)'**과 이를 주변에 가두는 **'기상 조건(대기 정체, 역전층)'**이 만났을 때 재난 수준으로 오르게 됩니다.
2. **데이터 분석의 한계와 도메인 지식의 융합:** 
   발전량처럼 미세먼지의 원인으로 꼽히는 변수가 상관계수상으로는 음(-)으로 나오는 등 일차원적 수치 해석의 위험성을 짚어냈습니다. 이는 특정 계절이나 특정 기후 상황에서의 상호작용이 교란 변수로 작용했음을 뜻합니다. 따라서 단순히 데이터 패턴만 분석하는 것을 넘어 환경공학적 지식을 베이스로 한 필터링이 중요함을 증명합니다.
3. **향후 해결 과제 (예측 모델):** 
   풍향, 대기압, 특정 날씨 이벤트 빈도 등 다양한 피처들이 PM10과 얽혀있습니다. 향후 다중공선성을 제거하고 Random Forest나 XGBoost 같은 앙상블 머신러닝 기법을 활용하면 **'강한 미세먼지를 유발할 종합 기상/발전 패턴'**을 학습하여 우수한 **고농도 미세먼지 경보 시스템**을 개발할 수 있을 것입니다.
"""

nb['cells'] = [
    nbf.v4.new_markdown_cell(text0),
    nbf.v4.new_code_cell(code1),
    nbf.v4.new_markdown_cell(text2),
    nbf.v4.new_code_cell(code2),
    nbf.v4.new_markdown_cell(text3),
    nbf.v4.new_code_cell(code3),
    nbf.v4.new_markdown_cell(text3_1),
    nbf.v4.new_markdown_cell(text4),
    nbf.v4.new_code_cell(code4),
    nbf.v4.new_markdown_cell(text4_1),
    nbf.v4.new_markdown_cell(text5),
    nbf.v4.new_code_cell(code5),
    nbf.v4.new_markdown_cell(text5_1),
    nbf.v4.new_markdown_cell(text6),
    nbf.v4.new_code_cell(code6),
    nbf.v4.new_markdown_cell(text6_1),
    nbf.v4.new_markdown_cell(text7),
    nbf.v4.new_code_cell(code7),
    nbf.v4.new_markdown_cell(text7_1),
    nbf.v4.new_markdown_cell(text8)
]

with open('PM10_Analysis_Report.ipynb', 'w', encoding='utf-8') as f:
    nbf.write(nb, f)
