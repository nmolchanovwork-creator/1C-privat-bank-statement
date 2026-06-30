import streamlit as st
import pandas as pd
import re
from datetime import datetime
import io

st.set_page_config(page_title="Конвертер ПриватБанк -> 1C", layout="centered")

st.title("🔄 Конвертер виписки ПриватБанк ➡️ 1С")
st.write("Завантажте оригінальну виписку з ПриватБанку. Програма сама знайде реквізити в шапці та сформує файл.")

uploaded_file = st.file_uploader("📥 Завантажте виписку Excel або CSV", type=["xlsx", "xlsm", "xls", "csv"])

if uploaded_file:
    try:
        # Завантаження файлу з обробкою кодувань для CSV
        if uploaded_file.name.endswith('.csv'):
            try:
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='utf-8')
            except UnicodeDecodeError:
                uploaded_file.seek(0)
                df = pd.read_csv(uploaded_file, header=None, dtype=str, encoding='cp1251')
        else:
            df = pd.read_excel(uploaded_file, header=None, dtype=str)

        # Ініціалізація змінних
        company_name, company_iban, company_inn = "", "", ""
        data_start_idx = 0

        # --- РОЗПІЗНАВАННЯ РЕКВІЗИТІВ (Шапка ПриватБанку) ---
        # Шукаємо реквізити в перших 20 рядках
        for i in range(min(20, len(df))):
            # Об'єднуємо рядок у текст, щоб легко шукати регулярками
            row_str = " ".join(df.iloc[i].dropna().astype(str))
            
            # Шукаємо Клієнта та ЄДРПОУ. Приклад: "Клієнт СIТIС КОМПАНI ТОВ, ЄДРПОУ 43275680"
            client_match = re.search(r"Клієнт\s+(.*?),\s*ЄДРПОУ\s+(\d+)", row_str, re.IGNORECASE)
            if client_match and not company_name:
                company_name = client_match.group(1).strip()
                company_inn = client_match.group(2).strip()

            # Шукаємо IBAN. Приклад: "Поточний рахунок № UA733052990000026006016708100"
            iban_match = re.search(r"(UA\d{27})", row_str)
            if iban_match and not company_iban:
                company_iban = iban_match.group(1)

            # Шукаємо рядок, де починаються заголовки колонок таблиці
            if "№ документа" in str(df.iloc[i, 0]):
                data_start_idx = i + 1
                break

        st.markdown("---")
        
        # --- РОЗУМНИЙ ІНТЕРФЕЙС ---
        if company_name and company_iban and company_inn:
            st.success(f"✅ **Розпізнано автоматично:**\n* **Компанія:** {company_name}\n* **ЄДРПОУ:** {company_inn}\n* **Рахунок:** {company_iban}")
        else:
            st.warning("⚠️ Не вдалося автоматично розпізнати всі реквізити з шапки виписки. Перевірте їх нижче.")
        
        company_name = st.text_input("Назва компанії (Власник)", value=company_name)
        company_iban = st.text_input("IBAN рахунку", value=company_iban)
        user_inn = st.text_input("📝 Введіть ЄДРПОУ (ІНН) вашої компанії *", value=company_inn)

        # --- ГЕНЕРАЦІЯ ФАЙЛУ ---
        if st.button("🚀 Згенерувати файл для 1С (XML)", type="primary"):
            
            if not user_inn or len(user_inn) < 8:
                st.error("❌ Будь ласка, введіть коректний ЄДРПОУ/ІНН (мінімум 8 цифр).")
                st.stop()
            if not company_iban.startswith("UA") or len(company_iban) < 29:
                st.error("❌ Перевірте правильність IBAN.")
                st.stop()

            company_mfo = company_iban[4:10]

            if data_start_idx == 0 or data_start_idx >= len(df):
                st.warning("❌ Не знайдено таблицю з транзакціями (шукали колонку '№ документа').")
                st.stop()

            # Відсікаємо шапку і залишаємо тільки рядки транзакцій
            data_df = df.iloc[data_start_idx:].copy()
            data_df = data_df[data_df[0].notna() & (data_df[0].str.strip() != "")]

            if data_df.empty:
                st.warning("❌ Не знайдено рядків з транзакціями.")
                st.stop()

            # Отримуємо дати для шапки XML
            try:
                dates_parsed = pd.to_datetime(data_df[1], dayfirst=True, errors='coerce').dropna()
                first_date = dates_parsed.min().strftime("%Y-%m-%d")
                last_date = dates_parsed.max().strftime("%Y-%m-%d")
            except:
                first_date = last_date = datetime.now().strftime("%Y-%m-%d")

            xml_lines = []
            xml_lines.append('<?xml version="1.0" encoding="Windows-1251"?>')
            xml_lines.append('<_1CClientBankExchange>')
            xml_lines.append('  <ВерсияФормата>2.00</ВерсияФормата>')
            xml_lines.append('  <Отправитель>Excel</Отправитель>')
            xml_lines.append(f'  <ДатаСоздания>{datetime.now().strftime("%Y-%m-%d")}</ДатаСоздания>')
            xml_lines.append(f'  <ДатаНачала>{first_date}</ДатаНачала>')
            xml_lines.append(f'  <ДатаКонца>{last_date}</ДатаКонца>')
            xml_lines.append(f'  <РасчСчет>{company_iban}</РасчСчет>')

            processed_count = 0
            for index, row in data_df.iterrows():
                # Перевіряємо чи це дійсно рядок з даними (чи є дата)
                raw_date = str(row[1]).strip()
                if not raw_date or raw_date.lower() == 'nan':
                    continue
                    
                date_val = pd.to_datetime(raw_date, dayfirst=True, errors='coerce').strftime("%Y-%m-%d")
                if date_val == 'NaT':
                    continue # Пропускаємо службові рядки, де дата не розпізнана

                current_doc_num = str(row[0]).strip()
                
                # Обробка суми. Прибираємо пробіли на випадок формату "10 000.00"
                amount_str = str(row[3]).replace(',', '.').replace(' ', '').strip()
                try: 
                    amount = float(amount_str)
                except: 
                    continue # Якщо сума не число — пропускаємо рядок
                
                # У ПриватБанку: від'ємна сума — витрати, додатня — надходження
                is_income = amount > 0
                abs_amount = "{:.2f}".format(abs(amount))
                
                # Зіставляємо індекси колонок за структурою ПриватБанку:
                # 5 - Призначення, 6 - ЄДРПОУ, 7 - Назва, 8 - Рахунок, 9 - МФО
                details = str(row[5]).strip() if pd.notna(row[5]) else ""
                cont_inn = str(row[6]).replace(" ", "").strip() if pd.notna(row[6]) else ""
                cont_name = str(row[7]).strip() if pd.notna(row[7]) else ""
                cont_iban = str(row[8]).replace(" ", "").strip() if pd.notna(row[8]) else ""
                cont_mfo = str(row[9]).replace(" ", "").strip() if pd.notna(row[9]) else ""
                
                if not cont_mfo and len(cont_iban) >= 10:
                    cont_mfo = cont_iban[4:10]
                    
                if not cont_inn.isdigit(): cont_inn = ""

                xml_lines.append('  <СекцияДокумент>')
                xml_lines.append(f'    <Номер>{current_doc_num}</Номер>')
                xml_lines.append(f'    <Дата>{date_val}</Дата>')

                if not is_income:
                    # ВИТРАТИ (Вихідні платежі)
                    xml_lines.append(f'    <Сумма>{abs_amount}</Сумма>')
                    xml_lines.append(f'    <Плательщик>{company_name}</Плательщик>')
                    xml_lines.append(f'    <ПлательщикОКПО>{user_inn}</ПлательщикОКПО>')
                    xml_lines.append(f'    <ПлательщикСчет>{company_iban}</ПлательщикСчет>')
                    xml_lines.append(f'    <ПлательщикМФО>{company_mfo}</ПлательщикМФО>')
                    xml_lines.append(f'    <Получатель>{cont_name}</Получатель>')
                    if cont_inn: xml_lines.append(f'    <ПолучательОКПО>{cont_inn}</ПолучательОКПО>')
                    xml_lines.append(f'    <ПолучательСчет>{cont_iban}</ПолучательСчет>')
                    xml_lines.append(f'    <ПолучательМФО>{cont_mfo}</ПолучательМФО>')
                else:
                    # НАДХОДЖЕННЯ (Вхідні платежі)
                    xml_lines.append(f'    <Сумма>{abs_amount}</Сумма>')
                    xml_lines.append(f'    <Плательщик>{cont_name}</Плательщик>')
                    if cont_inn: xml_lines.append(f'    <ПлательщикОКПО>{cont_inn}</ПлательщикОКПО>')
                    xml_lines.append(f'    <ПлательщикСчет>{cont_iban}</ПлательщикСчет>')
                    xml_lines.append(f'    <ПлательщикМФО>{cont_mfo}</ПлательщикМФО>')
                    xml_lines.append(f'    <Получатель>{company_name}</Получатель>')
                    xml_lines.append(f'    <ПолучательОКПО>{user_inn}</ПолучательОКПО>')
                    xml_lines.append(f'    <ПолучательСчет>{company_iban}</ПолучательСчет>')
                    xml_lines.append(f'    <ПолучательМФО>{company_mfo}</ПолучательМФО>')

                xml_lines.append(f'    <НазначениеПлатежа>{details}</НазначениеПлатежа>')
                xml_lines.append('  </СекцияДокумент>')
                processed_count += 1

            xml_lines.append('</_1CClientBankExchange>')

            xml_content = "\r\n".join(xml_lines)
            encoded_xml = xml_content.encode('windows-1251', errors='replace')
            
            st.success(f"🎉 Готово! Оброблено транзакцій: {processed_count}")
            
            now_str = datetime.now().strftime("%d%m%Y_%H%M%S")
            st.download_button(
                label="📥 Завантажити файл для 1С (.xml)",
                data=encoded_xml,
                file_name=f"Виписка_PRIVAT_{now_str}.xml",
                mime="application/xml",
                type="primary"
            )
            
    except Exception as e:
        st.error(f"❌ Сталася помилка при обробці: {e}")
