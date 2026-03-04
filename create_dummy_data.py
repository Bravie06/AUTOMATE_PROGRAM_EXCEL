import pandas as pd
import datetime

def create_mock_data():
    data = {
        'Period start time': ['01.28.2026', '01.28.2026', '01.28.2026', '01.29.2026', '01.29.2026'],
        'MRBTS/SBTS name': ['MRBTS-Bagarao_G18L18L8_EXN_202_MRBTS2'] * 5,
        'LNBTS name': ['Bagarao_L_EXN_202'] * 5,
        'LNCEL name': [
            'EXN_202_N_Bagarao_L8_1_PROD',
            'EXN_202_N_Bagarao_L8_2_PROD',
            'EXN_202_N_Bagarao_L8_3_PROD',
            'EXN_202_N_Bagarao_L8_1_PROD',
            'EXN_202_N_Bagarao_L8_2_PROD'
        ],
        'Cell Avail excl BLU': [100.00, 100.00, 100.00, 100.00, 100.00],
        'cell_avail_inc_PwS': [100.00] * 5,
        'ORA_Total_TRAFFIC_(DL+UL)': [1.51, 0.00, 0.88, 0.65, 0.09],
        'ORA_4G_LTE_DL_Traffic_Volume': [1.44, 0.00, 0.83, 0.57, 0.07],
        'ORA_4G_LTE_UL_Traffic_Volume': [0.07, 0.00, 0.05, 0.09, 0.02],
        'ORA_4G_CSSR_Without_VoLTE_new': [99.94, 100.00, 99.54, 98.60, 99.73],
        'ORA_4G_ERAB_Setup_SR_new': [100.00, 100.00, 99.70, 99.30, 100.00],
        'ORA_CSFB_SR': [98.36, 100.00, 100.00, 98.53, 100.00],
        'Average CQI': [12.2, 8.3, 9.6, 12.5, 9.2],
        'ORA_4G_Call_Drop_Wo_VoLTE_new': [0.36, 0.0, 0.29, 0.0, 0.0],
        'E-UTRAN Inter-Freq HO SR': [100.0, 100.0, 100.0, 100.0, 100.0], # Not in raw sample but required
        'E-UTRAN Intra-Freq HO SR': [96.61, 100.0, 95.89, 100.0, 100.0],
        'ORA_INTERRAT_HOSR_L2W': [100.0, 100.0, 100.0, 100.0, 100.0],
        'ORA_INTRARAT_HO_SR': [0.23, 0.0, 0.41, 0.23, 0.05],
        'UL_PRB_Load': [2.51, 2.02, 2.49, 2.21, 1.99],
        'DL_PRB_Load': [880.24, 347.50, 257.20, 1701.01, 1765.11],
        'ORA_LTE_UL_User_Throughput_new': [19815.26, 1034.59, 11869.71, 13680.67, 19793.19], # Actually UL vs DL was matched loosely here
        'ORA_LTE_DL_User_Throughput_new': [0, 0, 0, 0, 0],
        'ORA_AVG_UE_QUEUED_DL': [93.07, 99.46, 100.0, 81.36, 99.81],
        'RACH Stp Completion SR': [100.0] * 5
    }
    
    df = pd.DataFrame(data)
    df['Period start time'] = pd.to_datetime(df['Period start time'])
    df.to_excel('test_raw_data.xlsx', index=False)
    print("Created test_raw_data.xlsx successfully!")

if __name__ == "__main__":
    create_mock_data()
