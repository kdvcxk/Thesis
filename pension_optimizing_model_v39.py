import pandas as pd
import itertools
import os
import matplotlib.pyplot as plt
import matplotlib.ticker as mticker
os.chdir(r"C:\Users\T580\OneDrive\Asztali gép\SZSZII\Model_data")

#0. Alapadatok a modellhez
birth=1957
RETIREMENT_AGE_STANDARD=66
start=1980
MAX_DATA_YEAR=2025

#Pro-rata alkalmazása
OPTIMIZATION_USE_PRORATA= True #True: EU pro-rata számítás, False: nemzeti számítás
PLOTTING_USE_PRORATA= False 


SCENARIOS={
    "early": {
        "label":               "Rövid (korhatár előtt 2 évvel)",
        "start_work":          1980,
        "max_data_year":       2020,
        "total_career_years":  41,
        "retirement_age_diff": -2,},    # 64 éves kor=2 évvel a 66 előtt
    "normal": {
        "label":               "Normál (korhatárkor)",
        "start_work":          1980,
        "max_data_year":       2022,
        "total_career_years":  43,
        "retirement_age_diff":  0,},    # pontosan 66 évesen
    "late": {
        "label":               "Hosszú (korhatár után 3 évvel)",
        "start_work":          1980,
        "max_data_year":       2025,
        "total_career_years":  46,
        "retirement_age_diff": +3,},   # 69 éves kor=3 évvel a 66 után  
}


#1.Adatok betöltése

###GERMANY DATA
DE_gross_income_data= pd.read_excel("DE_Einkommen1980_2025.xlsx",engine="openpyxl")
DE_gross_income= DE_gross_income_data.iloc[8:53, [0,1]]
DE_gross_income.columns= ["year", "DE_avg_gross_wage"]
DE_gross_income["DE_avg_gross_wage"]= pd.to_numeric(DE_gross_income["DE_avg_gross_wage"], 
                                                     errors='coerce')
DE_gross_income["DE_avg_gross_wage"]= (DE_gross_income["DE_avg_gross_wage"].astype(int))*12
wage_2024=DE_gross_income.loc[DE_gross_income["year"]==2024, "DE_avg_gross_wage"].values[0]
new_row=pd.DataFrame({"year": [2025], "DE_avg_gross_wage": [round(wage_2024*1.019)]})
DE_gross_income=pd.concat([DE_gross_income, new_row], ignore_index=True)
DE_gross_income["year"]=DE_gross_income["year"].astype(int)

penpoints_de_data= pd.read_excel("DE_Rentenwert.xlsx", engine="openpyxl")
penpoints_de= penpoints_de_data.iloc[4:49, [0,11]]
penpoints_de= penpoints_de[penpoints_de.iloc[:, 0].astype(str).str.startswith('7')]
penpoints_de= penpoints_de.reset_index(drop=True)

penpoints_de.insert(2,"Point value EUR", penpoints_de.iloc[:, 1].apply(
        lambda x: float(str(x).replace(",", ".").replace(" DM",""))*0.511292 #márka átváltás
        if str(x).endswith("DM")
        else float(str(x).replace(",", ".").replace(" €",""))))
penpoints_de.columns.values[0]= "year"
penpoints_de["year"]= penpoints_de["year"].astype(str).str[2:]
penpoints_de["year"]= penpoints_de["year"].astype(int)

#hiányzó évek kitöltése
penpoints_de= penpoints_de.sort_values("year")
penpoints_de= penpoints_de.set_index("year")
full_years=range(start, penpoints_de.index.max()+1)
penpoints_de= penpoints_de.reindex(full_years)
penpoints_de=penpoints_de.bfill()   
penpoints_de=penpoints_de.ffill()
penpoints_de= penpoints_de.reset_index().rename(columns={"index": "year"})

###SWITZERLAND DATA

CHF_EUR_data= pd.read_csv('EUR_CHF_Historical_Data_1980_2025_mo.csv', 
                          encoding='utf-8-sig', quotechar=None, quoting=3)
CHF_EUR= CHF_EUR_data.iloc[:, [0, 1]].copy()
old_chf_date= CHF_EUR.columns[0]
new_chf_date= old_chf_date[1:]
CHF_EUR.rename(columns={old_chf_date: new_chf_date}, inplace=True)
CHF_EUR[new_chf_date]= CHF_EUR[new_chf_date].astype(str).str[1:]
old_price_col= CHF_EUR.columns[1]
new_price_col= old_price_col[2:-2]
CHF_EUR[old_price_col]= CHF_EUR[old_price_col].astype(str).str[2:-2]
CHF_EUR.rename(columns={old_price_col: new_price_col}, inplace=True)
CHF_EUR['Date']= pd.to_datetime(CHF_EUR['Date'], format='%m/%d/%Y', errors='coerce')
CHF_EUR['Date']= pd.to_datetime(CHF_EUR['Date'], dayfirst=True, errors='coerce')
CHF_EUR_filtered= CHF_EUR[(CHF_EUR['Date'].dt.month==7) 
                          & (CHF_EUR['Date'].dt.day==1)].copy()
CHF_EUR_filtered['year']= CHF_EUR_filtered['Date'].dt.year.astype(str)

CH_gross_income_data= pd.ExcelFile("CH_Einkommen1991_2024.xlsx")
CH_income=[]
for sheet in CH_gross_income_data.sheet_names:
    df= pd.read_excel("CH_Einkommen1991_2024.xlsx", sheet_name=sheet, header=None)
    value= df.iloc[21, 5]
    CH_income.append({"year": sheet, "fulltime_gross_wage_CHF": value})
CH_gross_income= pd.DataFrame(CH_income).sort_values("year")
CH_income_rel_change_1980_1991= pd.read_excel("CH_Einkommenveranderung_1980_1991.xlsx")
CH_income_rel_change_1980_1991= CH_income_rel_change_1980_1991.iloc[11:23, [0,4]]
CH_income_rel_change_1980_1991.columns= ["year", "Income change yoy"]

CH_AHV_max= pd.read_excel("CH_AHV_max_values_1980_2025.xlsx",engine="openpyxl")
CH_AHV_max= CH_AHV_max.set_index("years")
CH_gross_income['year']= CH_gross_income['year'].astype(int)
CH_gross_income['fulltime_gross_wage_CHF']= CH_gross_income['fulltime_gross_wage_CHF'].astype(float)

# kiegészítés 1980-ig
CH_income_rel_change_1980_1991['year']= CH_income_rel_change_1980_1991['year'].astype(int)
CH_income_rel_change_1980_1991.rename(columns=lambda x: x.strip(), inplace=True) 
CH_income_rel_change_1980_1991['Income change yoy']= CH_income_rel_change_1980_1991['Income change yoy'].astype(float)
wage_1991= CH_gross_income.loc[CH_gross_income['year']==1991, 'fulltime_gross_wage_CHF'].values[0]
calculated_wages= []
current_wage= wage_1991
changes_desc= CH_income_rel_change_1980_1991.sort_values('year', ascending=False)
for index, row in changes_desc.iterrows():
    year= int(row['year'])
    change_pct= row['Income change yoy']
    if year==1980:
        continue
    prev_year= year-1
    prev_wage= current_wage/(1+(change_pct/100))
    calculated_wages.append({
        "year": prev_year,
        "fulltime_gross_wage_CHF": round(prev_wage, 2)})
    current_wage= prev_wage

df_past_wages= pd.DataFrame(calculated_wages)
CH_gross_income= pd.concat([df_past_wages, CH_gross_income], ignore_index=True) #!
CH_gross_income= CH_gross_income.sort_values('year').reset_index(drop=True) #!
wage_2024_ch=CH_gross_income.loc[CH_gross_income["year"]==2024, "fulltime_gross_wage_CHF"].values[0]
new_row_ch=pd.DataFrame({"year": [2025], "fulltime_gross_wage_CHF": [round(wage_2024_ch*1.02, 2)]})
CH_gross_income=pd.concat([CH_gross_income, new_row_ch], ignore_index=True)
CH_gross_income=CH_gross_income.sort_values("year").reset_index(drop=True)

# BV garantált kamat historikus értékek
CH_BV_interest_data=pd.read_excel("CH_Garantiezins.xlsx", engine="openpyxl")
CH_BV_interest=CH_BV_interest_data.set_index("Year")


def load_aufwertung(filepath):
    xf=pd.ExcelFile(filepath)
    reval={}
    for sheet in xf.sheet_names:
        retirement_year=int(sheet)
        df=pd.read_excel(filepath, sheet_name=sheet,
                          header=None, usecols=[1, 2])
        rows={}
        for _, row in df.iterrows():
            key=row.iloc[0]
            val=row.iloc[1]
            if pd.isna(key) or pd.isna(val):
                continue
            try:
                val=float(val)
            except (ValueError, TypeError):
                continue
            if val>10:
                val=val/1000.0
            if isinstance(key, str) and "-" in key:
                parts=key.replace(" ", "").split("-")
                try:
                    y_start, y_end=int(parts[0]), int(parts[1])
                    for y in range(y_start, y_end+1):
                        rows[y]=val
                except ValueError:
                    pass
            else:
                try:
                    rows[int(key)]=val
                except (ValueError, TypeError):
                    pass
        reval[retirement_year]=rows
    return reval
CH_AHV_reval=load_aufwertung("CH_AHV_Aufwertungsfaktoren_2020_2022_2025.xlsx")

###AUSTRIA DATA

AT_gross_income_data= pd.read_excel("AT_Einkommen_1954_2024.xlsx", engine="openpyxl")
AT_gross_income= AT_gross_income_data.iloc[31:79, [0,1]]
AT_gross_income.columns= ["year", "fulltime_gross_wage"]
AT_gross_income["fulltime_gross_wage"]= pd.to_numeric(AT_gross_income["fulltime_gross_wage"]*12, 
                                                      errors="coerce")
#Jahreszwölftel, azaz az éves fizetés/12 szerepel az adatokban
new_row=pd.DataFrame({"year": [2025], "fulltime_gross_wage": [60500]})
AT_gross_income=pd.concat([AT_gross_income, new_row], ignore_index=True)
AT_gross_income["year"]= pd.to_numeric(AT_gross_income["year"], 
                                                      errors="coerce")
# bérváltozás
AT_gross_income=AT_gross_income.sort_values("year").copy()
AT_gross_income["wage_change_yoy"]=(AT_gross_income["fulltime_gross_wage"]
    .pct_change()*100)
AT_gross_income["wage_change_yoy"]=(AT_gross_income["wage_change_yoy"].fillna(0))

AT_contribution_max= pd.read_excel("AT_max_pension_contributions_1980_2025.xlsx",engine="openpyxl")
AT_contribution_max= AT_contribution_max.set_index("years")


# Bónusz/málusz számító segédfüggvény

# AHV halasztási tábla
AHV_BONUS_TABLE={
    1: {(0,2): 0.052, (3,5): 0.066, (6,8): 0.080, (9,11): 0.094},
    2: {(0,2): 0.108, (3,5): 0.123, (6,8): 0.139, (9,11): 0.155},
    3: {(0,2): 0.171, (3,5): 0.188, (6,8): 0.205, (9,11): 0.222},
    4: {(0,2): 0.240, (3,5): 0.258, (6,8): 0.277, (9,11): 0.296},
    5: {(0,2): 0.315},
}

def calc_adjustment_factor(country, retirement_age_diff):

    diff_years =abs(retirement_age_diff)
    diff_months=diff_years*12
    is_early=retirement_age_diff<0

    if country=='DE':
        if is_early:
            capped_months=min(diff_months, 48)
            factor=1.0-capped_months*0.003
        else:
            factor=1.0+diff_months*0.005
        return factor, None

    elif country=='CH':
        if is_early:
            capped_years=min(diff_years, 2)
            ahv_factor=1.0-capped_years*0.068
            bv_conv_factor=0.068*(1.0-capped_years*0.034)
        else:
            capped_years=min(diff_years+1, 5)
            if capped_years in AHV_BONUS_TABLE:
                ahv_bonus=AHV_BONUS_TABLE[capped_years][(0, 2)]
            else:
                ahv_bonus=0
            if diff_years==0:
                ahv_bonus=0
            ahv_factor=1.0+ahv_bonus
            bv_conv_factor=0.068*(1.0+capped_years*0.034)
        return ahv_factor, bv_conv_factor

    elif country=='AT':
        if is_early:
            capped_months=min(diff_months, 36)
            factor=1.0-capped_months*0.00425 
        else:
            capped_months=min(diff_months, 36)
            factor=1.0+capped_months*0.00425
        return factor, None
    return 1.0, None


#2. Nyugdíjszámító függvények

total_career_years= MAX_DATA_YEAR-start+1

#2.1. GERMAN PENSION
def calc_de_pension_prorata(start_year, end_year, penpoints_de,
                            total_career_years, retirement_age_diff=0,
                            use_prorata=OPTIMIZATION_USE_PRORATA):
    relevant=penpoints_de[
        (penpoints_de["year"]>=start_year) &
        (penpoints_de["year"]<=end_year)]
    if relevant.empty:
        return 0.0
    de_years_worked=len(relevant)
    current_value=relevant.iloc[-1]["Point value EUR"]


    if use_prorata:
        retirement_year_eu=start+total_career_years-1  
        theoretical_relevant=penpoints_de[
            (penpoints_de["year"]>=start) &
            (penpoints_de["year"]<=retirement_year_eu)]
        theoretical_total_points=len(theoretical_relevant)  # 1 pont/év
        theoretical_point_value= theoretical_relevant.iloc[-1]["Point value EUR"]
        theoretical_eu_monthly= theoretical_total_points*theoretical_point_value
    
        prorata_factor=de_years_worked/total_career_years
        prorata_monthly= theoretical_eu_monthly*prorata_factor
    
        if de_years_worked>=5:
            base_pension=max(prorata_monthly, de_years_worked*current_value)
        else:
            base_pension=prorata_monthly
    else:
        base_pension=de_years_worked*current_value
    
    adj_factor, _=calc_adjustment_factor('DE', retirement_age_diff)
    retirement_age=end_year-birth
    if retirement_age_diff<0 and total_career_years<35 and retirement_age>63:
        adj_factor=0

    boosted_pension=base_pension*adj_factor
    max_pension=88*current_value
    return min(boosted_pension, max_pension)

#2.2. SWISS PENSION
def calc_swiss_pension_prorata(birth_year, start_year, end_year,
                               total_career_years, retirement_age_diff=0,
                               use_prorata=OPTIMIZATION_USE_PRORATA,
                               reval_end_year_override=None):
    total_salary=0
    years_worked=0
    bv_capital=0.0

    reval_lookup=reval_end_year_override if reval_end_year_override else end_year
    available_years=sorted(CH_AHV_reval.keys())
    if reval_lookup in CH_AHV_reval:
        reval_table=CH_AHV_reval[reval_lookup]
    else:
        closest=min(available_years, key=lambda y: abs(y-reval_lookup))
        reval_table=CH_AHV_reval[closest]


    #BV számítás
    for year in range(start_year, end_year+1):
        if year in CH_AHV_max.index:
            max_ahv_monthly=float(CH_AHV_max.loc[year, "max_ahv_mo"])
        else:
            print("Missing max AHV")
        max_ahv_annual=max_ahv_monthly*12

        coordination_deduction=max_ahv_annual*(7/8)
        entry_threshold=max_ahv_annual*(3/4)
        min_coordinated_salary=max_ahv_annual*(1/8)
        max_coordinated_salary=max_ahv_annual*(17/8)

        row=CH_gross_income[CH_gross_income["year"].astype(int)==year]
        if row.empty:
            continue
        annual_salary=float(row["fulltime_gross_wage_CHF"].iloc[0])
        reval_factor=reval_table.get(year, 1.0)
        valorised_salary=annual_salary*reval_factor
        total_salary+=valorised_salary
        years_worked+= 1
        age=year-birth_year

        if bv_capital>0:
            bv_rate=float(CH_BV_interest.loc[year, "Guaranteed interest"]) \
                         if year in CH_BV_interest.index else 0.01
            bv_capital*=(1+bv_rate)

        if age>=25 and annual_salary>=entry_threshold:
            coordinated_salary=annual_salary-coordination_deduction
            coordinated_salary=max(min_coordinated_salary,
                                     min(coordinated_salary, max_coordinated_salary))
            if   25<=age<=34: contribution_rate=0.07
            elif 35<=age<=44: contribution_rate=0.10
            elif 45<=age<=54: contribution_rate=0.15
            elif 55<=age<=65: contribution_rate=0.18
            else:
                contribution_rate=0.0
            bv_capital+=coordinated_salary*contribution_rate

    if years_worked==0:
        return 0.0
    
    # AHV számítás
    
    average_annual_salary=total_salary/years_worked

    ahv_lookup_year=reval_end_year_override if reval_end_year_override else end_year
    
    if ahv_lookup_year in CH_AHV_max.index:
        max_ahv_monthly_final=float(CH_AHV_max.loc[ahv_lookup_year, "max_ahv_mo"])
    else:
        print("Missing max AHV")
    max_ahv_annual_final=max_ahv_monthly_final*12

    ahv_lower_bound=max_ahv_annual_final*0.5
    ahv_upper_bound=max_ahv_annual_final*3
    ahv_breakpoint =ahv_upper_bound/2

    if average_annual_salary<=ahv_lower_bound:
        base_ahv=max_ahv_monthly_final/2
    elif average_annual_salary>=ahv_upper_bound:
        base_ahv=max_ahv_monthly_final
    elif average_annual_salary<=ahv_breakpoint:
        base_ahv=(74/100*max_ahv_monthly_final/2)+(13/600*average_annual_salary)
    else:
        base_ahv=(104/100*max_ahv_monthly_final/2)+(8/600*average_annual_salary)

    ahv_ratio=min(years_worked/44.0, 1.0)
    monthly_ahv_chf=base_ahv*ahv_ratio

    if use_prorata:
        retirement_year_eu=start+total_career_years-1
        total_salary_eu=0
        years_worked_eu=0
        reval_table_eu=CH_AHV_reval.get(retirement_year_eu,
                          CH_AHV_reval[min(CH_AHV_reval.keys(),
                          key=lambda y: abs(y-retirement_year_eu))])
    
        for year in range(start, retirement_year_eu+1):
            row=CH_gross_income[CH_gross_income["year"].astype(int)==year]
            if row.empty:
                continue
            annual_salary=float(row["fulltime_gross_wage_CHF"].iloc[0])
            reval_factor=reval_table_eu.get(year, 1.0)
            total_salary_eu+=annual_salary*reval_factor
            years_worked_eu+=1
    
        avg_salary_eu=total_salary_eu/years_worked_eu if years_worked_eu>0 else 0

        if retirement_year_eu in CH_AHV_max.index:
            max_ahv_eu=float(CH_AHV_max.loc[retirement_year_eu, "max_ahv_mo"])
        else:
            max_ahv_eu=max_ahv_monthly_final
    
        ahv_lower_eu=max_ahv_eu*12*0.5
        ahv_upper_eu=max_ahv_eu*12*3
        ahv_break_eu=ahv_upper_eu/2
    
        if avg_salary_eu<=ahv_lower_eu: 
            base_ahv_eu=max_ahv_eu/2
        elif avg_salary_eu>=ahv_upper_eu:
            base_ahv_eu=max_ahv_eu
        elif avg_salary_eu<=ahv_break_eu:
            base_ahv_eu=(74/100*max_ahv_eu/2)+(13/600*avg_salary_eu)
        else:
            base_ahv_eu=(104/100*max_ahv_eu/2)+(8/600*avg_salary_eu)
    
        theoretical_ahv_ratio=min(total_career_years/44.0, 1.0)
        theoretical_ahv_monthly=base_ahv_eu*theoretical_ahv_ratio
    
        prorata_factor=years_worked/total_career_years
        prorata_ahv_monthly=theoretical_ahv_monthly*prorata_factor
        actual_ahv_monthly =max(prorata_ahv_monthly, monthly_ahv_chf) \
                              if years_worked>=1 else prorata_ahv_monthly

    else:
        actual_ahv_monthly=monthly_ahv_chf 

    ahv_adj_factor, bv_conv_factor=calc_adjustment_factor('CH', retirement_age_diff)
    actual_ahv_monthly*=ahv_adj_factor

    if bv_conv_factor is None:
        bv_conv_factor=0.068
    annual_bv_chf=bv_capital*bv_conv_factor
    monthly_bv_chf=annual_bv_chf/12.0
    total_monthly_chf=actual_ahv_monthly+monthly_bv_chf

    try:
        exchange_rate=float(CHF_EUR_filtered.loc[
            CHF_EUR_filtered["year"]==str(end_year), "Price"].iloc[0])
    except IndexError:
        print(f"nem található árfolyam {end_year} évre")
        exchange_rate=1.05

    total_monthly_eur=total_monthly_chf/exchange_rate

    return {
        "Years_Worked":              years_worked,
        "Average_Annual_Salary_CHF": round(average_annual_salary, 2),
        "ProRata_Factor_AHV":        round(years_worked/total_career_years, 4),
        "AHV_CHF_per_month":         round(actual_ahv_monthly, 2),
        "BV_Capital_CHF":            round(bv_capital, 2),
        "BV_CHF_per_month":          round(monthly_bv_chf, 2),
        f"Exchange_Rate_{end_year}": round(exchange_rate, 4),
        "Total_monthly_EUR":         round(total_monthly_eur, 2)}


#2.3. AUSTRIAN PENSION
def calc_austrian_pension_prorata(birth_year, start_year, end_year,
                                  salary_df, total_career_years,
                                  retirement_age_diff=0, use_prorata=OPTIMIZATION_USE_PRORATA):
    salary_df=salary_df.set_index("year")
    wage_change_idx=AT_gross_income.set_index("year")["wage_change_yoy"]
    at_years_worked=end_year-start_year+1
    theoretical_credit=0.0
    no_valorisation_years={end_year, end_year-1}

    for year in range(start_year, end_year+1):
        max_annual_basis=float(AT_contribution_max.loc[year, "Yearly_max"]) \
                           if year in AT_contribution_max.index \
                           else float(AT_contribution_max.loc[2025, "Yearly_max"])
        if year in wage_change_idx.index and year not in no_valorisation_years:
            wage_factor=1+wage_change_idx.loc[year-1]/100
            theoretical_credit*=wage_factor
        wage=salary_df.loc[year, "fulltime_gross_wage"] \
                        if year in salary_df.index else 0
        relevant_wage=min(wage, max_annual_basis)
        theoretical_credit+=relevant_wage*0.0178

    national_monthly=theoretical_credit/12
    
    retirement_year_eu=start+total_career_years-1  # 2020, 2022, vagy 2025
    no_valorisation_years_eu={retirement_year_eu, retirement_year_eu-1}
    theoretical_credit_eu=0.0
    
    for year in range(start, retirement_year_eu+1):
        max_annual_basis=float(AT_contribution_max.loc[year, "Yearly_max"]) \
                           if year in AT_contribution_max.index \
                           else float(AT_contribution_max.loc[2025, "Yearly_max"])
        if year in wage_change_idx.index and year not in no_valorisation_years_eu:
            wage_factor=1+wage_change_idx.loc[year-1]/100
            theoretical_credit_eu*=wage_factor
        wage=salary_df.loc[year, "fulltime_gross_wage"] \
               if year in salary_df.index else 0
        relevant_wage=min(wage, max_annual_basis)
        theoretical_credit_eu+=relevant_wage*0.0178
    
    theoretical_eu_monthly=theoretical_credit_eu/12

    if use_prorata:
        prorata_factor=at_years_worked/total_career_years
        prorata_monthly=theoretical_eu_monthly*prorata_factor
        
        if at_years_worked>=15: 
                    base_monthly=max(national_monthly, prorata_monthly)
        else:
            base_monthly=prorata_monthly
    else:
        base_monthly=national_monthly  

    adj_factor, _=calc_adjustment_factor('AT', retirement_age_diff)
    if retirement_age_diff<0 and total_career_years<40:
        print(f" AT feltétel: korai nyugdíjhoz 40 év kell, "
              f"de csak {at_years_worked} év van → nem kapható járadék")
        adj_factor=0

    actual_monthly=base_monthly*adj_factor
    gross_monthly =actual_monthly

    return {
        "AT_Years_Worked":            at_years_worked,
        "ProRata_Factor":             round(at_years_worked/total_career_years, 4),
        "Theoretical_Monthly_EUR":    float(round(national_monthly if not use_prorata else theoretical_eu_monthly, 1)),
        "Monthly_Gross_Pension_EUR":  float(round(gross_monthly, 1)),
        "Monthly_Net_Pension_EUR":    float(round(actual_monthly, 1))}



NET_WAGE_FACTOR={'DE': 0.64,'CH': 0.672, 'AT': 0.683,} #egyszerűsítés: mostani szabályozás

def get_de_monthly_wage_eur(year):
    row= DE_gross_income[DE_gross_income["year"]==year]
    if not row.empty:
        gross=float(row["DE_avg_gross_wage"].iloc[0])/12
        return gross*NET_WAGE_FACTOR['DE']
    return None

def get_ch_monthly_wage_eur(year):
    row= CH_gross_income[CH_gross_income["year"].astype(int)== year]
    if row.empty:
        return None
    salary_chf= float(row["fulltime_gross_wage_CHF"].iloc[0])
    rate_row= CHF_EUR_filtered[CHF_EUR_filtered["year"]== str(year)]
    exch_rate= float(rate_row["Price"].iloc[0]) if not rate_row.empty else 1.05
    gross=(salary_chf/exch_rate)/12
    return gross*NET_WAGE_FACTOR['CH']

def get_at_monthly_wage_eur(year):
    df= AT_gross_income.copy()
    df["year"]= pd.to_numeric(df["year"], errors="coerce")
    row= df[df["year"]==year]
    if row.empty:
        return None
    gross=float(row["fulltime_gross_wage"].iloc[0])/12 
    #alapból 14 havi kifizetés van, de itt havi fizetéseket, nyugíjakat vetünk össze
    return gross*NET_WAGE_FACTOR['AT']


#3. Optimalizáció (Brute Force) 
###Feltétel: Minden országban LEGALÁBB 5 évet kell tölteni
###Célfüggvény: Súlyozott NHR vagy nyugdíjösszeg maximalizálása

best_combination= None
best_details= None
max_score= 0.0

NET_PENSION_FACTOR={'DE': 0.9024,'CH': 0.939,'AT': 0.836,}

###Kombinációk:pl. összeg= 45 és mindhárom érték ≥5
###(pl. x-5+y-5+z-5= 30 → C(32,2)= 496 kombináció × 6 (3!) variáció= 2 976 iteráció)
###(30 évet osztunk fel, 2 "válaszfal")
def run_optimization(scenario_key, objective='NHR'): 
    sc=SCENARIOS[scenario_key]
    MAX_DATA_YEAR=sc["max_data_year"]
    start_work=sc["start_work"]
    total_career_years=sc["total_career_years"]
    ret_diff=sc["retirement_age_diff"]
    total_years=MAX_DATA_YEAR-start_work+1

    combinations=[
    seq for seq in itertools.product(range(total_years+1), repeat=3)
        if sum(seq)==total_years and all(y>=5 for y in seq)]
    permutations_list=list(itertools.permutations(['DE', 'CH', 'AT']))
    print(f"\n[{scenario_key.upper()} | {objective}] Számítás... "
          f"Összesen {len(combinations)*len(permutations_list)} lehetőség")
    

    best_combination=None
    best_details=None
    max_score=0.0

    for comb in combinations:
        for perm in permutations_list:
            current_year=start_work
            weighted_NHR_sum=0.0
            total_pension=0.0
            valid=True
            details_tmp={}

            for i in range(3):
                country=perm[i]
                years_spent=comb[i]
                start_year=current_year
                end_year=current_year+years_spent-1

                if country=='DE':
                    monthly_pension_eur=calc_de_pension_prorata(
                        start_year, end_year, penpoints_de,
                        total_career_years, ret_diff,
                        use_prorata=OPTIMIZATION_USE_PRORATA)
                    monthly_pension_eur*=NET_PENSION_FACTOR['DE']
                    last_monthly_wage_eur=get_de_monthly_wage_eur(end_year)

                elif country=='CH':
                    res=calc_swiss_pension_prorata(
                        birth_year=birth, start_year=start_year,
                        end_year=end_year, total_career_years=total_career_years,
                        retirement_age_diff=ret_diff,
                        use_prorata=OPTIMIZATION_USE_PRORATA)
                    if isinstance(res, dict) and "Total_monthly_EUR" in res:
                        monthly_pension_eur=res["Total_monthly_EUR"]
                        monthly_pension_eur*=NET_PENSION_FACTOR['CH']
                    else:
                        valid=False; break
                    last_monthly_wage_eur=get_ch_monthly_wage_eur(end_year)

                elif country=='AT':
                    res=calc_austrian_pension_prorata(
                        birth_year=birth, start_year=start_year,
                        end_year=end_year, salary_df=AT_gross_income,
                        total_career_years=total_career_years,
                        retirement_age_diff=ret_diff,
                        use_prorata=OPTIMIZATION_USE_PRORATA)
                    if isinstance(res, dict) and "Monthly_Gross_Pension_EUR" in res:
                        monthly_pension_eur=res["Monthly_Gross_Pension_EUR"]*NET_PENSION_FACTOR['AT']
                    else:
                        valid=False; break
                    last_monthly_wage_eur=get_at_monthly_wage_eur(end_year)

                if last_monthly_wage_eur is None or last_monthly_wage_eur<=0:
                    valid=False; break

                NHR=monthly_pension_eur/last_monthly_wage_eur
                weighted_NHR_sum+=NHR*years_spent
                total_pension+=monthly_pension_eur
                details_tmp[country]={
                    "start": start_year, "end": end_year, "years": years_spent,
                    "monthly_pension_eur": round(monthly_pension_eur, 2),
                    "last_monthly_wage_eur": round(last_monthly_wage_eur, 2),
                    "NHR": round(NHR, 4),
                }
                current_year+=years_spent

            if not valid:
                continue

            # célfüggvény kiválasztása
            score=(weighted_NHR_sum/total_years) if objective=='NHR' \
                    else total_pension

            if score>max_score:
                max_score=score
                best_combination={
                    "Order": perm,
                    "Years": comb,
                    "Weighted_Avg_NHR": round(weighted_NHR_sum/total_years, 4),
                    "Weighted_Avg_NHR_pct": round(weighted_NHR_sum/total_years*100, 2),
                    "Total_pension_EUR": round(total_pension, 2),
                }
                best_details=details_tmp

    return best_combination, best_details, total_career_years, start_work




#4. EREDMÉNY KIÍRÁSA

# portfóliós NHR-hez a bérnövekedés
def get_wage_at_retirement(country, last_work_year, retirement_year):
    if country=='DE':
        return get_de_monthly_wage_eur(retirement_year)
    elif country=='CH':
        return get_ch_monthly_wage_eur(retirement_year)
    elif country=='AT':
        df=AT_gross_income.copy()
        df["year"]=pd.to_numeric(df["year"], errors="coerce")
        row_last=df[df["year"]==last_work_year]
        row_ret =df[df["year"]==retirement_year]
        if row_last.empty or row_ret.empty:
            return get_at_monthly_wage_eur(last_work_year)
        wage_last=float(row_last["fulltime_gross_wage"].iloc[0])
        wage_ret =float(row_ret["fulltime_gross_wage"].iloc[0])
        return (wage_last*(wage_ret/wage_last)/12)*NET_WAGE_FACTOR['AT']
    return None


results_by_scenario={}
results_by_scenario_p={}

for key in SCENARIOS:
    bc, bd, tcy, sc_start=run_optimization(key, objective='NHR')
    results_by_scenario[key]={"best_combination": bc, "best_details": bd,
                                "total_career_years": tcy, "start_work": sc_start}
    bc2, bd2, tcy2, sc_start2=run_optimization(key, objective='pension')
    results_by_scenario_p[key]={"best_combination": bc2, "best_details": bd2,
                                  "total_career_years": tcy2, "start_work": sc_start2}

def _print_scenario_result(key, sc_data, results_label=""):
    sc=SCENARIOS[key]
    bc=sc_data["best_combination"]
    bd=sc_data["best_details"]
    ret_age=RETIREMENT_AGE_STANDARD+sc["retirement_age_diff"]

    print(f"\n{'='*65}")
    print(f"OPTIMÁLIS ÉLETÚT [{results_label}] – {sc['label']}")
    print(f"Nyugdíjba vonulás kora: {ret_age} év")
    print(f"{'='*66}")
    if not bc:
        print("Nem található érvényes kombináció.")
        return

    print(f"Sorrend: {' → '.join(bc['Order'])}")
    print(f"Évek eloszlása: {dict(zip(bc['Order'], bc['Years']))}")
    print(f"\nSúlyozott NHR:        {bc['Weighted_Avg_NHR_pct']:.2f}%")
    print(f"Összes havi nyugdíj:  {bc['Total_pension_EUR']:,.2f} EUR")
    print("\nRészletes lebontás:")

    
    retirement_year=sc["max_data_year"]  
    total_pension_sum=0.0
    indexed_wage_sum =0.0

    for country in bc['Order']:
        d=bd[country]
        total_pension_sum+=d['monthly_pension_eur']
        adj_map={
            'DE': calc_adjustment_factor('DE', sc["retirement_age_diff"])[0],
            'CH': calc_adjustment_factor('CH', sc["retirement_age_diff"])[0],
            'AT': calc_adjustment_factor('AT', sc["retirement_age_diff"])[0],
        }
        adj=adj_map[country]
        
        indexed_wage=get_wage_at_retirement(
            country, d['end'], retirement_year)
        indexed_wage_sum+=indexed_wage if indexed_wage else 0.0
        
        print(f"\n  [{country}]  {d['start']}–{d['end']}  ({d['years']} év)")
        print(f"  Havi nyugdíj (EUR)             : {d['monthly_pension_eur']:>10.2f}")
        print(f"  Bónusz/málusz szorzó           : {adj:.4f}  ({(adj-1)*100:+.2f}%)")
        print(f"  Utolsó nettó havi bér (EUR)    : {d['last_monthly_wage_eur']:>10.2f}")
        print(f"  NHR                            : {d['NHR']*100:>9.2f}%")
        print(f"  Indexált bér ({country}, {d['end']}→{retirement_year}): "
              f"{indexed_wage:,.2f} EUR")

    avg_indexed_wage=indexed_wage_sum/3
    portfolio_NHR=total_pension_sum/avg_indexed_wage if avg_indexed_wage>0 else 0.0

    print(f"\n  {'─'*50}")
    print(f"  Összes havi nyugdíj:         {total_pension_sum:>10.2f} EUR")
    print(f"  Indexált bérek átlaga:            {avg_indexed_wage:>10.2f} EUR")
    print(f"  Portfólió NHR:               {portfolio_NHR*100:>9.2f}%")
    print(f"  Időarányos súlyozott NHR:    {bc['Weighted_Avg_NHR_pct']:>9.2f}%")


# 4a. NHR optimum kiírása
print("\n"+"="*70)
print("OPTIMALIZÁCIÓ 1: SÚLYOZOTT NHR MAXIMALIZÁLÁSA")
print("="*70)
for key, sc_data in results_by_scenario.items():
    _print_scenario_result(key, sc_data, results_label="NHR-optimum")

# 4b. Pension optimum kiírása 
print("\n"+"="*70)
print("OPTIMALIZÁCIÓ 2: ÖSSZES HAVI NYUGDÍJ MAXIMALIZÁLÁSA")
print("="*70)
for key, sc_data in results_by_scenario_p.items():
    _print_scenario_result(key, sc_data, results_label="Pension-optimum")



#5. ÁBRÁZOLÁS, TÁBLÁZATOK
country_colors= {'DE': '#1FACCF', 'CH': '#CF1F67', 'AT': '#1FCFB8'}


# Tábla az embertípusokra
table_rows=[]
for key in SCENARIOS:
    sc=SCENARIOS[key]
    ret_age=RETIREMENT_AGE_STANDARD+sc["retirement_age_diff"]
    adj_de, _=calc_adjustment_factor('DE', sc["retirement_age_diff"])
    adj_at, _=calc_adjustment_factor('AT', sc["retirement_age_diff"])
    adj_ch, bv_cf=calc_adjustment_factor('CH', sc["retirement_age_diff"])

    for label, res_dict in [("NHR-opt", results_by_scenario),
                             ("Pension-opt", results_by_scenario_p)]:
        sc_data=res_dict[key]
        bc=sc_data["best_combination"]
        bd=sc_data["best_details"]
        if not bc:
            continue
        total_pension=sum(bd[c]["monthly_pension_eur"] for c in bc['Order'])
        total_nhr=sum(bd[c]["NHR"] for c in bc['Order'])
        table_rows.append({
            "Scenárió":               sc["label"],
            "Optimum":                label,
            "Nyugdíjkor":             ret_age,
            "Sorrend":                " → ".join(bc['Order']),
            "Havi nyugdíj (€)": round(total_pension, 2),
            "Súlyozott NHR (%)":      bc['Weighted_Avg_NHR_pct'],
            "Egyszerű összeg NHR (%)": round(total_nhr, 2),
            "DE BM":                 f"{(adj_de-1)*100:+.1f}%",
            "CH AHV BM":             f"{(adj_ch-1)*100:+.1f}%",
            "AT BM":                 f"{(adj_at-1)*100:+.1f}%",
        })

df_table=pd.DataFrame(table_rows)
print("\n\nÖSSZEHASSONLÍTÓ TÁBLÁZAT (mindkét optimum)")
print(df_table.to_string(index=False))

# Excel exportálás
df_table.to_excel("Optimalizacio_Osszehasonlitas.xlsx", index=False, engine="openpyxl")
print(f"✓ Fájl elérési útvonala: {os.path.abspath('Optimalizacio_Osszehasonlitas.xlsx')}")
#python export_table.py




### Nyugdíjösszegek, ha végig csak az egyik országban dolgozik - hosszú ÉP
fig, ax=plt.subplots(figsize=(12, 6))

scenario_styles={"late":{"ls": "-",  "lw": 2.5, "alpha": 1.0}}

for key, style in scenario_styles.items():
    MAX_DATA_YEAR_plot=SCENARIOS[key]["max_data_year"]
    total_career_years=SCENARIOS[key]["total_career_years"]
    plot_years  =list(range(start, MAX_DATA_YEAR_plot+1))
    worked_years=list(range(1, len(plot_years)+1))

    if key=="late":
        fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(MAX_DATA_YEAR_plot)]
    else:
        fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(SCENARIOS["normal"]["max_data_year"])]
    fixed_chf_eur=float(fixed_rate_row["Price"].iloc[0]) if not fixed_rate_row.empty else 1.05

    MIN_YEARS={'DE': 5, 'CH': 1, 'AT': 15}
    
    de_cap, ch_cap_ahv_only, at_cap, ch_cap_full=[], [], [], []
    for y in plot_years:
        pm=calc_de_pension_prorata(start, y, penpoints_de,
                                     total_career_years, use_prorata=False)
        de_cap.append((pm or 0)*12)
    
        res=calc_swiss_pension_prorata(birth_year=birth, start_year=start,
                                         end_year=y,
                                         total_career_years=total_career_years,
                                         use_prorata=False)
        if isinstance(res, dict):
            ahv_annual=res["AHV_CHF_per_month"]*12*fixed_chf_eur
            bv_annual =res["BV_CHF_per_month"] *12*fixed_chf_eur
            ch_cap_ahv_only.append(ahv_annual)
            ch_cap_full.append(ahv_annual+bv_annual)
        else:
            ch_cap_ahv_only.append(0.0)
            ch_cap_full.append(0.0)
    
        res2=calc_austrian_pension_prorata(birth_year=birth, start_year=start,
                                              end_year=y,
                                              salary_df=AT_gross_income.copy(),
                                              total_career_years=total_career_years,
                                              use_prorata=False)
        at_cap.append(res2["Monthly_Gross_Pension_EUR"]*12)
    
    label_suffix=" (Hosszú, 46 év)"
    
    def split_and_plot(ax, worked_years, values, color, min_yr, label, 
                       marker, markersize, lw=2.5, alpha=1.0):
        """Szaggatott vonal a jogosultság előtt, folytonos utána."""
        x_pre=[w for w in worked_years if w<=min_yr]
        y_pre=[values[i] for i, w in enumerate(worked_years) if w<=min_yr]
        if x_pre:
            ax.plot(x_pre, y_pre, color=color, lw=lw, alpha=0.4,
                    linestyle='--', marker=None)

        x_post=[w for w in worked_years if w>=min_yr]
        y_post=[values[i] for i, w in enumerate(worked_years) if w>=min_yr]
        if x_post:
            ax.plot(x_post, y_post, color=color, lw=lw, alpha=alpha,
                    linestyle='-', label=label,
                    marker=marker if markersize>0 else None,  # ← marker elrejtése ha 0
                    markersize=markersize)
            if markersize>0:
                ax.plot(x_post[0], y_post[0], color=color, alpha=alpha,
                        marker=marker, markersize=markersize*2, zorder=5)
    
    split_and_plot(ax, worked_years, de_cap,       country_colors['DE'],
                   MIN_YEARS['DE'], f"DE{label_suffix}", 
                   marker='o', markersize=3)
    split_and_plot(ax, worked_years, ch_cap_full,  country_colors['CH'],
                   MIN_YEARS['CH'], f"CH{label_suffix}",
                   marker='o', markersize=3)
    split_and_plot(ax, worked_years, ch_cap_ahv_only, country_colors['CH'],
                   MIN_YEARS['CH'], f"CH csak AHV{label_suffix}", lw=1.5, 
                   alpha=0.3,  marker='o', markersize=0)
    split_and_plot(ax, worked_years, at_cap,       country_colors['AT'],
                   MIN_YEARS['AT'], f"AT{label_suffix}",
                   marker='o', markersize=3)
    
    for country, min_yr in MIN_YEARS.items():
        ax.axvline(x=min_yr, color=country_colors[country],
               lw=1.8, linestyle='--', alpha=0.45)

annotation_data=[
    (worked_years[-1], de_cap[-1], country_colors['DE'], "DE", 1.0),
    (worked_years[-1], ch_cap_full[-1], country_colors['CH'], "CH (teljes)", 1.0),
    (worked_years[-1], ch_cap_ahv_only[-1], country_colors['CH'], "CH (csak AHV)", 0.3),
    (worked_years[-1], at_cap[-1], country_colors['AT'], "AT", 1.0), 
]

for x_val, y_val, color, label, alpha in annotation_data:
    ax.annotate(
        f"{int(y_val):,} €".replace(",", " "),
        xy=(x_val, y_val),
        xytext=(8, 0),
        textcoords="offset points",
        color=color,
        fontsize=10,
        fontweight='bold',
        va='center',
        alpha=alpha,
    )


ax.set_title("Éves nyugdíjérték ha végig egy országban dolgozik\n"
             "Hosszú (H) életpálya",
             fontsize=12, fontweight='bold')
ax.set_xlabel("Ledolgozott évek száma", fontsize=11)
ax.set_ylabel("Éves nyugdíjérték (EUR)", fontsize=11)
ax.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,} €".replace(",", " ")))
ax.xaxis.set_major_locator(mticker.MultipleLocator(2))
ax.legend(fontsize=10, loc="upper left", ncol=2)
ax.grid(True, linestyle='--', alpha=0.3)
ax.set_xlim(0, 46)
ax.set_ylim(bottom=0)

plt.tight_layout()
plt.savefig("nyugdij_toke_felhalmozodas_orszgonkent_hosszu_EP.png", dpi=150)
plt.show()


### NHR számítás – végig egy országban dolgozik (Hosszú ÉP)
key="late"
sc =SCENARIOS[key]
MAX_DATA_YEAR_plot=sc["max_data_year"]
total_career_years=sc["total_career_years"]

de_last_wage=get_de_monthly_wage_eur(MAX_DATA_YEAR_plot)
ch_last_wage=get_ch_monthly_wage_eur(MAX_DATA_YEAR_plot)
at_last_wage=get_at_monthly_wage_eur(MAX_DATA_YEAR_plot)

de_monthly=calc_de_pension_prorata(start, MAX_DATA_YEAR_plot, penpoints_de,
                                     total_career_years, use_prorata=False)
de_monthly_net=(de_monthly or 0)*NET_PENSION_FACTOR['DE']

res_ch=calc_swiss_pension_prorata(birth_year=birth, start_year=start,
                                    end_year=MAX_DATA_YEAR_plot,
                                    total_career_years=total_career_years,
                                    use_prorata=False)
if isinstance(res_ch, dict):
    ch_monthly_gross=res_ch["AHV_CHF_per_month"]+res_ch["BV_CHF_per_month"]
    fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(MAX_DATA_YEAR_plot)]
    fixed_chf_eur=float(fixed_rate_row["Price"].iloc[0]) \
                       if not fixed_rate_row.empty else 1.05
    ch_monthly_eur=ch_monthly_gross/fixed_chf_eur
    ch_monthly_net=ch_monthly_eur*NET_PENSION_FACTOR['CH']
else:
    ch_monthly_net=0.0

res_at=calc_austrian_pension_prorata(birth_year=birth, start_year=start,
                                       end_year=MAX_DATA_YEAR_plot,
                                       salary_df=AT_gross_income.copy(),
                                       total_career_years=total_career_years,
                                       use_prorata=False)
at_monthly_net=res_at["Monthly_Gross_Pension_EUR"]*NET_PENSION_FACTOR['AT']

# NHR számítás
de_nhr=de_monthly_net/de_last_wage if de_last_wage else None
ch_nhr=ch_monthly_net/ch_last_wage if ch_last_wage else None
at_nhr=at_monthly_net/at_last_wage if at_last_wage else None

# Táblázat
nhr_rows=[
    {"Ország": "DE",
     "Havi bruttó nyugdíj (EUR)":  round((de_monthly or 0), 2),
     "Havi nettó nyugdíj (EUR)":   round(de_monthly_net, 2),
     "Utolsó nettó havi bér (EUR)": round(de_last_wage, 2),
     "NHR (%)": round(de_nhr*100, 2) if de_nhr else "-"},
    {"Ország": "CH",
     "Havi bruttó nyugdíj (EUR)":  round(ch_monthly_eur, 2) if isinstance(res_ch, dict) else "-",
     "Havi nettó nyugdíj (EUR)":   round(ch_monthly_net, 2),
     "Utolsó nettó havi bér (EUR)": round(ch_last_wage, 2),
     "NHR (%)": round(ch_nhr*100, 2) if ch_nhr else "-"},
    {"Ország": "AT",
     "Havi bruttó nyugdíj (EUR)":  round(res_at["Monthly_Gross_Pension_EUR"], 2),
     "Havi nettó nyugdíj (EUR)":   round(at_monthly_net, 2),
     "Utolsó nettó havi bér (EUR)": round(at_last_wage, 2),
     "NHR (%)": round(at_nhr*100, 2) if at_nhr else "-"},
]

df_nhr=pd.DataFrame(nhr_rows)
print("\n\nNHR – VÉGIG EGY ORSZÁGBAN DOLGOZIK (Hosszú, 46 év)")
print(df_nhr.to_string(index=False))

#=============================================================



### Nyugdíjfelhalmozódás az optimális életút mentén-NHR Optimum

annot_offset_y={"early": 0, "normal": 1500, "late": 3000}
annot_offset_x={"early": 0.5, "normal": 0, "late": -0.5}

line_styles={
    "early":{"lw": 2.5, "alpha": 0.6, "ls": "--", "marker": "s"},
    "normal":{"lw": 2.5, "alpha": 1.0, "ls": "-",  "marker": "o"},
    "late":{"lw": 2.5, "alpha": 0.6, "ls": "-.", "marker": "^"},
    }
fig3, ax3=plt.subplots(figsize=(14, 7))


for key, sc_data in results_by_scenario.items():
    bc=sc_data["best_combination"]
    bd=sc_data["best_details"]
    total_career_years=sc_data["total_career_years"]
    if not bc:
        continue

    ls=line_styles[key]
    offset =0.0
    prev_x =None
    prev_y =None
    
    sc_label_full=SCENARIOS[key]["label"]
    ax3.plot([], [], color='black',
         linewidth=ls["lw"], alpha=ls["alpha"],
         linestyle=ls["ls"], marker=ls["marker"],
         label=sc_label_full)

    for country in bc['Order']:
        d=bd[country]
        seg_x, seg_y=[], []
    
        if prev_x is not None:
            seg_x.append(prev_x)
            seg_y.append(prev_y)
    
        if country=='CH':
            fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(MAX_DATA_YEAR)] 
            fixed_chf_eur_seg=float(fixed_rate_row["Price"].iloc[0]) \
                if not fixed_rate_row.empty else 1.05
        
        for y in range(d['start'], d['end']+1):
            worked=y-start+1
            ret_diff=SCENARIOS[key]["retirement_age_diff"]
            
            if country=='DE':
                pm=calc_de_pension_prorata(d['start'], y, penpoints_de,
                                             total_career_years, ret_diff,
                                             use_prorata=PLOTTING_USE_PRORATA)
            elif country=='CH':
                res=calc_swiss_pension_prorata(birth_year=birth,
                                                 start_year=d['start'], end_year=y,
                                                 total_career_years=total_career_years,
                                                 retirement_age_diff=ret_diff,
                                                 use_prorata=PLOTTING_USE_PRORATA,
                                                 reval_end_year_override=MAX_DATA_YEAR)
                if isinstance(res, dict):
                    total_chf=res["AHV_CHF_per_month"]+res["BV_CHF_per_month"]
                    pm=total_chf/fixed_chf_eur_seg
                else:
                    pm=0.0
            elif country=='AT':
                res=calc_austrian_pension_prorata(
                    birth_year=birth, start_year=d['start'], end_year=y,
                    salary_df=AT_gross_income.copy(), 
                    total_career_years=total_career_years,
                    retirement_age_diff=ret_diff,
                    use_prorata=PLOTTING_USE_PRORATA)
                pm=res['Monthly_Gross_Pension_EUR']
    
            seg_x.append(worked)
            seg_y.append(pm*12+offset)

        is_first=(country==bc['Order'][0])
        ax3.plot(seg_x, seg_y,
                 color=country_colors[country],
                 linewidth=ls["lw"], alpha=ls["alpha"],
                 linestyle=ls["ls"], marker=ls["marker"], markersize=2,
                 label=f" {country} ({d['start']}–{d['end']})")

        ax3.axvline(x=seg_x[-1], color=country_colors[country],
                    linestyle=':', linewidth=1, alpha=0.4)
        mid_x=seg_x[len(seg_x)//2]
        mid_y=seg_y[len(seg_y)//2]
        sc_tag={"normal": "N", "early": "R", "late": "H"}[key]
        ax3.annotate(f"{country}({sc_tag})", 
                     xy=(mid_x+annot_offset_x[key], mid_y+annot_offset_y[key]),
                     fontsize=10, fontweight='bold',
                     color=country_colors[country],
                     alpha=ls["alpha"], ha='center', va='bottom',
                     bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.8))

        offset=seg_y[-1]
        prev_x=seg_x[-1]
        prev_y=seg_y[-1]

# seg_y[-1] nem érhető el utólag ==> végső y érték újraszámítása:
for key, sc_data in results_by_scenario.items():
    bc=sc_data["best_combination"]
    bd=sc_data["best_details"]
    total_career_years=sc_data["total_career_years"]
    if not bc:
        continue

    running_offset=0.0
    for country in bc['Order']:
        d=bd[country]
        ret_diff=SCENARIOS[key]["retirement_age_diff"]

        if country=='CH':
            fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(MAX_DATA_YEAR)] 
            fixed_chf_eur_seg=float(fixed_rate_row["Price"].iloc[0]) \
                if not fixed_rate_row.empty else 1.05
            res=calc_swiss_pension_prorata(birth_year=birth,
                                             start_year=d['start'], end_year=d['end'],
                                             total_career_years=total_career_years,
                                             retirement_age_diff=ret_diff,
                                             use_prorata=PLOTTING_USE_PRORATA,
                                             reval_end_year_override=MAX_DATA_YEAR)
            pm_last=(res["AHV_CHF_per_month"]+res["BV_CHF_per_month"]) \
                      /fixed_chf_eur_seg if isinstance(res, dict) else 0.0
        elif country=='DE':
            pm_last=calc_de_pension_prorata(d['start'], d['end'], penpoints_de,
                                              total_career_years, ret_diff,
                                              use_prorata=PLOTTING_USE_PRORATA) or 0.0
        elif country=='AT':
            res=calc_austrian_pension_prorata(birth_year=birth,
                                               start_year=d['start'], end_year=d['end'],
                                               salary_df=AT_gross_income.copy(),
                                               total_career_years=total_career_years,
                                               retirement_age_diff=ret_diff,
                                               use_prorata=PLOTTING_USE_PRORATA)
            pm_last=res['Monthly_Gross_Pension_EUR']

        final_y=pm_last*12+running_offset
        running_offset=final_y

    alpha=line_styles[key]["alpha"]
    last_x=bd[bc['Order'][-1]]['end']-start+1

    ax3.annotate(
        f"{int(final_y):,} €".replace(",", " "),
        xy=(last_x, final_y),
        xytext=(-7, 0),
        textcoords="offset points",
        color="black",
        fontsize=11,
        fontweight='bold',
        alpha=alpha,
        va='center',
        clip_on=False,
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.8)
    )


ax3.set_title("Optimális életút – Éves nyugdíjérték (NHR-optimum)\n"
              "Életpályák-szaggatott: rövid,  folytonos: normál, pontozott: hosszú",
              fontsize=12, fontweight='bold', pad=15)
ax3.set_xlabel("Ledolgozott évek száma", fontsize=12)
ax3.set_ylabel("Éves nyugdíjérték (EUR)", fontsize=12)
ax3.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,} €".replace(",", " ")))
ax3.xaxis.set_major_locator(mticker.MultipleLocator(2))
ax3.xaxis.set_minor_locator(mticker.MultipleLocator(1))
ax3.legend(fontsize=9, loc='upper left', ncol=2)
ax3.grid(True, linestyle='--', alpha=0.3)
ax3.set_xlim(1, 49) 
ax3.set_ylim(bottom=0)

plt.tight_layout(rect=[0, 0, 0, 1])
plt.savefig("optimalis_elettut_nhr_optimum.png", dpi=150)
plt.show()



#================================================================


### Nyugdíjfelhalmozódás az optimális életút mentén – PENSION optimum

fig4, ax4=plt.subplots(figsize=(14, 7))
annot_offset_y={"early": -1100, "normal": 300, "late": 1900}
annot_offset_x={"early": 0.5, "normal": 0, "late": -0.5}

for key, sc_data in results_by_scenario_p.items(): 
    bc=sc_data["best_combination"]
    bd=sc_data["best_details"]
    total_career_years=sc_data["total_career_years"]
    if not bc:
        continue

    ls=line_styles[key]
    offset =0.0
    prev_x =None
    prev_y =None

    sc_label_full=SCENARIOS[key]["label"]
    ax4.plot([], [], color='black',
             linewidth=ls["lw"], alpha=ls["alpha"],
             linestyle=ls["ls"], marker=ls["marker"],
             label=sc_label_full)

    for country in bc['Order']:
        d=bd[country]
        seg_x, seg_y=[], []

        if prev_x is not None:
            seg_x.append(prev_x)
            seg_y.append(prev_y)

        if country=='CH':
            fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"] ==str(MAX_DATA_YEAR)] 
            fixed_chf_eur_seg=float(fixed_rate_row["Price"].iloc[0]) \
                if not fixed_rate_row.empty else 1.05

        for y in range(d['start'], d['end']+1):
            worked=y-start+1
            ret_diff=SCENARIOS[key]["retirement_age_diff"]

            if country=='DE':
                pm=calc_de_pension_prorata(d['start'], y, penpoints_de,
                                             total_career_years, ret_diff,
                                             use_prorata=PLOTTING_USE_PRORATA)
            elif country=='CH':
                res=calc_swiss_pension_prorata(birth_year=birth,
                                                 start_year=d['start'], end_year=y,
                                                 total_career_years=total_career_years,
                                                 retirement_age_diff=ret_diff,
                                                 use_prorata=PLOTTING_USE_PRORATA,
                                                 reval_end_year_override=MAX_DATA_YEAR)
                if isinstance(res, dict):
                    total_chf=res["AHV_CHF_per_month"]+res["BV_CHF_per_month"]
                    pm=total_chf/fixed_chf_eur_seg
                else:
                    pm=0.0
            elif country=='AT':
                res=calc_austrian_pension_prorata(
                    birth_year=birth, start_year=d['start'], end_year=y,
                    salary_df=AT_gross_income.copy(),             
                    total_career_years=total_career_years,
                    retirement_age_diff=ret_diff,
                    use_prorata=PLOTTING_USE_PRORATA)
                pm=res['Monthly_Gross_Pension_EUR']

            seg_x.append(worked)
            seg_y.append(pm*12+offset)

        ax4.plot(seg_x, seg_y,
                 color=country_colors[country],
                 linewidth=ls["lw"], alpha=ls["alpha"],
                 linestyle=ls["ls"], marker=ls["marker"], markersize=2,
                 label=f"  {country} ({d['start']}–{d['end']})")

        ax4.axvline(x=seg_x[-1], color=country_colors[country],
                    linestyle=':', linewidth=1, alpha=0.4)
        mid_x=seg_x[len(seg_x)//2]
        mid_y=seg_y[len(seg_y)//2]
        sc_tag={"normal": "N", "early": "R", "late": "H"}[key]
        ax4.annotate(f"{country}({sc_tag})", 
                     xy=(mid_x+annot_offset_x[key], mid_y+annot_offset_y[key]),
                     fontsize=11, fontweight='bold',
                     color=country_colors[country],
                     alpha=ls["alpha"], ha='center', va='bottom',
                     bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.8))

        offset=seg_y[-1]
        prev_x=seg_x[-1]
        prev_y=seg_y[-1]

for key, sc_data in results_by_scenario_p.items(): 
    bc=sc_data["best_combination"]
    bd=sc_data["best_details"]
    total_career_years=sc_data["total_career_years"]
    if not bc:
        continue

    running_offset=0.0
    for country in bc['Order']:
        d=bd[country]
        ret_diff=SCENARIOS[key]["retirement_age_diff"]

        if country=='CH':
            fixed_rate_row=CHF_EUR_filtered[CHF_EUR_filtered["year"]==str(MAX_DATA_YEAR)] 
            fixed_chf_eur_seg=float(fixed_rate_row["Price"].iloc[0]) \
                if not fixed_rate_row.empty else 1.05
            res=calc_swiss_pension_prorata(birth_year=birth,
                                             start_year=d['start'], end_year=d['end'],
                                             total_career_years=total_career_years,
                                             retirement_age_diff=ret_diff,
                                             use_prorata=PLOTTING_USE_PRORATA,
                                             reval_end_year_override=MAX_DATA_YEAR)
            pm_last=(res["AHV_CHF_per_month"]+res["BV_CHF_per_month"]) \
                      /fixed_chf_eur_seg if isinstance(res, dict) else 0.0
        elif country=='DE':
            pm_last=calc_de_pension_prorata(d['start'], d['end'], penpoints_de,
                                              total_career_years, ret_diff,
                                              use_prorata=PLOTTING_USE_PRORATA) or 0.0
        elif country=='AT':
            res=calc_austrian_pension_prorata(birth_year=birth,
                                               start_year=d['start'], end_year=d['end'],
                                               salary_df=AT_gross_income.copy(),
                                               total_career_years=total_career_years,
                                               retirement_age_diff=ret_diff,
                                               use_prorata=PLOTTING_USE_PRORATA)
            pm_last=res['Monthly_Gross_Pension_EUR']

        final_y=pm_last*12+running_offset
        running_offset=final_y

    alpha=line_styles[key]["alpha"]
    last_x=bd[bc['Order'][-1]]['end']-start+1

    ax4.annotate( 
        f"{int(final_y):,} €".replace(",", " "),
        xy=(last_x, final_y),
        xytext=(1, 7),
        textcoords="offset points",
        color="black",
        fontsize=11,
        fontweight='bold',
        alpha=alpha,
        va='center',
        clip_on=False,
        bbox=dict(boxstyle="round,pad=0.2", fc="white", ec="none", alpha=0.8)
    )

ax4.set_title("Optimális életút – Éves nyugdíjérték (Nyugdíjösszeg-optimum)\n"
              "Életpályák-szaggatott: rövid,  folytonos: normál, pontozott: hosszú",
              fontsize=12, fontweight='bold', pad=15)
ax4.set_xlabel("Ledolgozott évek száma", fontsize=12)
ax4.set_ylabel("Éves nyugdíjérték (EUR)", fontsize=12)
ax4.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,} €".replace(",", " ")))
ax4.xaxis.set_major_locator(mticker.MultipleLocator(2))
ax4.xaxis.set_minor_locator(mticker.MultipleLocator(1))
ax4.legend(fontsize=9, loc='upper left', ncol=2)
ax4.grid(True, linestyle='--', alpha=0.3)
ax4.set_xlim(1, 49)
ax4.set_ylim(bottom=0)

plt.tight_layout()
plt.savefig("optimalis_elettut_nyugdijosszeg_optimum.png", dpi=150)
plt.show()


### Indexált éves nyugdíjkifizetés – 65 éves nyugdíjbavonulástól

# Várható élettartam 65 éves kortól (OECD, férfi/nő)
LIFE_EXPECTANCY = {
    'CH': (20.5, 23.0),
    'AT': (18.5, 21.6),
    'DE': (17.9, 21.2),
}

# Éves nyugdíjindexálási ráták (20 éves átlag)
PENSION_GROWTH = {
    'DE': 0.0238,
    'AT': 0.0233,
    'CH': 0.0153,
}

ret_diff_65 = 65 - RETIREMENT_AGE_STANDARD  # = -1

key_ref  = "normal"
sc_ref   = SCENARIOS[key_ref]
tcy_ref  = sc_ref["total_career_years"]   # 43

# Havi nettó nyugdíjak kiszámítása
de_monthly_65 = calc_de_pension_prorata(
    start, sc_ref["max_data_year"], penpoints_de,
    tcy_ref, retirement_age_diff=ret_diff_65, use_prorata=False)
de_net_65 = (de_monthly_65 or 0) * NET_PENSION_FACTOR['DE']

res_ch_65 = calc_swiss_pension_prorata(
    birth_year=birth, start_year=start,
    end_year=sc_ref["max_data_year"],
    total_career_years=tcy_ref,
    retirement_age_diff=ret_diff_65, use_prorata=False)
if isinstance(res_ch_65, dict):
    fixed_rate_row_65 = CHF_EUR_filtered[
        CHF_EUR_filtered["year"] == str(sc_ref["max_data_year"])]
    fce_65 = float(fixed_rate_row_65["Price"].iloc[0]) \
              if not fixed_rate_row_65.empty else 1.05
    ch_gross_65 = res_ch_65["AHV_CHF_per_month"] + res_ch_65["BV_CHF_per_month"]
    ch_net_65   = (ch_gross_65 / fce_65) * NET_PENSION_FACTOR['CH']
else:
    ch_net_65 = 0.0

res_at_65 = calc_austrian_pension_prorata(
    birth_year=birth, start_year=start,
    end_year=sc_ref["max_data_year"],
    salary_df=AT_gross_income.copy(),
    total_career_years=tcy_ref,
    retirement_age_diff=ret_diff_65, use_prorata=False)
at_net_65 = res_at_65["Monthly_Gross_Pension_EUR"] * NET_PENSION_FACTOR['AT']

monthly_pensions= {'DE': de_net_65, 'CH': ch_net_65, 'AT': at_net_65}

fig5, ax5= plt.subplots(figsize=(13, 7))

max_years = 25
years_axis = list(range(0, max_years + 1))  

for country in ['DE', 'CH', 'AT']:
    monthly= monthly_pensions[country]
    annual_init= monthly * 12
    color= country_colors[country]
    growth_rate= PENSION_GROWTH[country]
    le_m, le_f= LIFE_EXPECTANCY[country]

    annual_values= [annual_init*(1 + growth_rate) ** y for y in years_axis]

    def annual_at(y, av=annual_values):
        y_lo= int(y)
        y_hi= min(y_lo+1, len(av) - 1)
        frac= y-y_lo
        return av[y_lo]*(1 - frac)+av[y_hi] * frac

    val_male= annual_at(le_m)
    val_female= annual_at(le_f)

    # Vonal
    growth_male= ((1+growth_rate)**le_m-1)*100
    growth_female= ((1+growth_rate)**le_f-1)*100
    
    ax5.plot(years_axis, annual_values,
             color=color, lw=2.5, marker='o', markersize=4,
             label=f"{country} növekedés: +{growth_male:.1f}% férfi / +{growth_female:.1f}% női".replace(",", " "))

    ax5.axvspan(le_m, le_f, alpha=0.10, color=color)
    ax5.axvline(x=le_m, color=color, lw=1.2, ls='--', alpha=0.6)
    ax5.axvline(x=le_f, color=color, lw=1.2, ls=':',  alpha=0.6)

    ax5.annotate(
        f"férfi\n{le_m} év\n{int(val_male):,} €".replace(",", " "),
        xy=(le_m, val_male),
        xytext=(-70, 10), textcoords="offset points",
        color=color, fontsize=11, fontweight='bold',
        arrowprops=dict(arrowstyle='->', color=color, lw=1),
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=color, alpha=0.9))

    ax5.annotate(
        f"női\n{le_f} év\n{int(val_female):,} €".replace(",", " "),
        xy=(le_f, val_female),
        xytext=(5, -50), textcoords="offset points",
        color=color, fontsize=11, fontweight='bold',
        arrowprops=dict(arrowstyle='->', color=color, lw=1),
        bbox=dict(boxstyle="round,pad=0.25", fc="white", ec=color, alpha=0.9))
    
    ax5.annotate(
       f"{int(annual_init):,} €".replace(",", " "),
       xy=(2, annual_init+4000),                       
       xytext=(2, annual_init+4000),         
       fontsize=11, fontweight='bold', color=color,
       ha='right', va='center',
       bbox=dict(boxstyle="round,pad=0.3", fc="white", ec=color, alpha=0.92),
       arrowprops=dict(arrowstyle='->', color=color, lw=1.0,
                       connectionstyle="arc3,rad=0.0"))

ax5.set_title(
    f"Indexált éves nyugdíjkifizetés (65 éves nyugdíjbavonulás)\n"
    f"Normál (43 éves) életpálya │ Sáv: 65 éves várható élettartam │"
    f"Indexálás: DE {PENSION_GROWTH['DE']*100:.2f}%  AT {PENSION_GROWTH['AT']*100:.2f}%   CH {PENSION_GROWTH['CH']*100:.2f}%",
    fontsize=12, fontweight='bold')
ax5.set_xlabel("Nyugdíjas évek száma (65 éves kortól)", fontsize=12)
ax5.set_ylabel("Éves nettó kifizetés (EUR)", fontsize=12)
ax5.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,} €".replace(",", " ")))
ax5.xaxis.set_major_locator(mticker.MultipleLocator(2))
ax5.xaxis.set_minor_locator(mticker.MultipleLocator(1))

ax5_top = ax5.twiny()
ax5_top.set_xlim(ax5.get_xlim())
ax5_top.set_xticks(range(0, max_years + 1, 2))
ax5_top.set_xticklabels([str(65 + i) for i in range(0, max_years + 1, 2)])
ax5_top.set_xlabel("Életkor", fontsize=10)

ax5.legend(fontsize=11, loc='upper left')
ax5.grid(True, linestyle='--', alpha=0.3)
ax5.set_xlim(-0.3, max_years)
current_top = max(annual_init * (1 + PENSION_GROWTH[c]) ** max_years 
                  for c, annual_init in [(c, monthly_pensions[c]*12) 
                  for c in ['DE','CH','AT']])
ax5.set_ylim(bottom=0, top=current_top + 5000)

plt.tight_layout()
plt.savefig("indexalt_eves_nyugdijkifizetes_65.png", dpi=150)
plt.show()





### Kulcsparaméterek – DE pontérték, CH AHV max, AT járulékalap max

REF_KEY= "late"
sc_re= SCENARIOS[REF_KEY]
tcy_ref= 46 #long
end_ref= 2025       
ret_diff_ref= sc_ref["retirement_age_diff"]   

fixed_chf_eur_ref = float(
    CHF_EUR_filtered[CHF_EUR_filtered["year"] == str(end_ref)]["Price"].iloc[0]
) if not CHF_EUR_filtered[CHF_EUR_filtered["year"] == str(end_ref)].empty else 1.05


plot_years = list(range(start, end_ref + 1))

de_one_point = []
for y in plot_years:
    row = penpoints_de[penpoints_de["year"] == y]
    rv  = float(row["Point value EUR"].iloc[0]) if not row.empty else 0.0
    de_one_point.append(rv)

ch_ahv_max_eur_fixed = []
for y in plot_years:
    max_mo_chf = float(CH_AHV_max.loc[y, "max_ahv_mo"]) \
                 if y in CH_AHV_max.index else float(CH_AHV_max.iloc[-1]["max_ahv_mo"])
    ch_ahv_max_eur_fixed.append(max_mo_chf / fixed_chf_eur_ref)  # fix 2025-ös árfolyam

at_max_monthly = []
for y in plot_years:
    annual_max = float(AT_contribution_max.loc[y, "Yearly_max"]) \
                 if y in AT_contribution_max.index \
                 else float(AT_contribution_max.loc[2025, "Yearly_max"])
    at_max_monthly.append(annual_max / 14)

fig, (axA, axB, axC) = plt.subplots(1, 3, figsize=(18, 5.5))
fig.suptitle(
    "Kulcsparaméterek alakulása 1980–2025",
    fontsize=20, fontweight='bold', y=0.99, color = "gray")

x_ticks       = range(1980, 2026, 9)
x_tick_labels = [str(y) for y in x_ticks]

# DE Pontérték
axA.fill_between(plot_years, de_one_point, alpha=0.2, color=country_colors['DE'])
axA.plot(plot_years, de_one_point,
         color=country_colors['DE'], lw=2.5, marker='o', markersize=3)
axA.axvline(x=2002, color='royalblue', lw=2, ls=':', alpha=0.8)
axA.annotate("DM→EUR", xy=(2002, min(de_one_point) * 1.08),
             xytext=(4, 0), textcoords="offset points",
             fontsize=16, color='royalblue')
axA.annotate(
    f"{de_one_point[-1]:.2f} €",
    xy=(end_ref, de_one_point[-1]),
    xytext=(-100, -20), textcoords="offset points",
    fontsize=16, color=country_colors['DE'], fontweight='bold',
    bbox=dict(boxstyle="round,pad=0.25", fc="white",
              ec=country_colors['DE'], alpha=0.9),
    arrowprops=dict(arrowstyle='->', color=country_colors['DE'], lw=1))
axA.set_title("DE Pontérték",
              fontsize=18, fontweight='bold', color=country_colors['DE'])
axA.set_ylabel("EUR/hó", fontsize=13)
axA.yaxis.set_major_formatter(mticker.FuncFormatter(lambda x, 
                                                    _: f"{int(x):,}".replace(",", " ")))
axA.tick_params(axis='both', labelsize=14)
axA.set_xticks(x_ticks)
axA.set_xticklabels(x_tick_labels, rotation=45)
axA.grid(True, linestyle='--', alpha=0.3)
axA.set_xlim(1980, end_ref + 1)
axA.set_ylim(bottom=0)

# CH AHV max – fix árfolyamon
axB.fill_between(plot_years, ch_ahv_max_eur_fixed,
                 alpha=0.2, color=country_colors['CH'])
axB.plot(plot_years, ch_ahv_max_eur_fixed,
         color=country_colors['CH'], lw=2.5, marker='o', markersize=3)
axB.annotate(
    f"{int(ch_ahv_max_eur_fixed[-1]):,} €".replace(",", " "),
    xy=(end_ref, ch_ahv_max_eur_fixed[-1]),
    xytext=(-120, -7), textcoords="offset points",
    fontsize=16, color=country_colors['CH'], fontweight='bold',
    bbox=dict(boxstyle="round,pad=0.25", fc="white",
              ec=country_colors['CH'], alpha=0.9),
    arrowprops=dict(arrowstyle='->', color=country_colors['CH'], lw=1))
axB.set_title("CH Öregségi nyugdíj havi járadék maximum",
              fontsize=18, fontweight='bold', color=country_colors['CH'])
axB.set_xlabel("Év", fontsize=13)
axB.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,}".replace(",", " ")))
axB.tick_params(axis='both', labelsize=14)
axB.set_xticks(x_ticks)
axB.set_xticklabels(x_tick_labels, rotation=45)
axB.grid(True, linestyle='--', alpha=0.3)
axB.set_xlim(1980, end_ref + 1)
axB.set_ylim(bottom=0)

# AT járulékalap-max
axC.fill_between(plot_years, at_max_monthly, alpha=0.2, color=country_colors['AT'])
axC.plot(plot_years, at_max_monthly,
         color=country_colors['AT'], lw=2.5, marker='o', markersize=3)
axC.annotate(
    f"{int(at_max_monthly[-1]):,} €".replace(",", " "),
    xy=(end_ref, at_max_monthly[-1]),
    xytext=(-100, -20), textcoords="offset points",
    fontsize=16, color=country_colors['AT'], fontweight='bold',
    bbox=dict(boxstyle="round,pad=0.25", fc="white",
              ec=country_colors['AT'], alpha=0.9),
    arrowprops=dict(arrowstyle='->', color=country_colors['AT'], lw=1))
axC.set_title("AT Havi maximum járulékalap",
              fontsize=18, fontweight='bold', color=country_colors['AT'])
axC.yaxis.set_major_formatter(
    mticker.FuncFormatter(lambda x, _: f"{int(x):,}".replace(",", " ")))
axC.tick_params(axis='both', labelsize=14)
axC.set_xticks(x_ticks)
axC.set_xticklabels(x_tick_labels, rotation=45)
axC.grid(True, linestyle='--', alpha=0.3)
axC.set_xlim(1980, end_ref + 1)
axC.set_ylim(bottom=0)

plt.tight_layout()
plt.savefig("kulcsparameterek_alakulasa.png", dpi=150, bbox_inches='tight')
plt.show()

