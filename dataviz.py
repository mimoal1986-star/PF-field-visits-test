# utils/dataviz.py
# draft 4.1 
import pandas as pd
import numpy as np
import streamlit as st
from datetime import datetime
from io import BytesIO
from visit_calculator import visit_calculator

class DataVisualizer:

    def __init__(self):
        self.region_mapping = {
            'AD': 'Республика Адыгея', 'AL': 'Алтайский край', 'AM': 'Амурская область',
            'AR': 'Архангельская область', 'AS': 'Астраханская область', 'BK': 'Республика Башкортостан',
            'BL': 'Белгородская область', 'BR': 'Брянская область', 'BU': 'Республика Бурятия',
            'CK': 'Чукотский автономный округ', 'CL': 'Челябинская область', 'CN': 'Чеченская Республика',
            'CV': 'Чувашская Республика', 'DA': 'Республика Дагестан', 'DN': 'Донецкая Народная Республика',
            'GA': 'Республика Алтай', 'IN': 'Республика Ингушетия', 'IR': 'Иркутская область',
            'IV': 'Ивановская область', 'KA': 'Камчатский край', 'KB': 'Кабардино-Балкарская Республика',
            'KC': 'Карачаево-Черкесская Республика', 'KD': 'Краснодарский край', 'KE': 'Кемеровская область',
            'KG': 'Калужская область', 'KH': 'Хабаровский край', 'KI': 'Республика Карелия',
            'KK': 'Республика Хакасия', 'KL': 'Республика Калмыкия', 'KM': 'Ханты-Мансийский автономный округ',
            'KN': 'Калининградская область', 'KO': 'Республика Коми', 'KS': 'Курская область',
            'KT': 'Костромская область', 'KU': 'Курганская область', 'KV': 'Кировская область',
            'KY': 'Красноярский край', 'LG': 'Луганская Народная Республика', 'LN': 'Ленинградская область',
            'LP': 'Липецкая область', 'MC': 'Московская область', 'ME': 'Республика Марий Эл',
            'MG': 'Магаданская область', 'MM': 'Мурманская область', 'MR': 'Республика Мордовия',
            'MS': 'Московская область', 'NG': 'Новгородская область', 'NN': 'Ненецкий автономный округ',
            'NO': 'Республика Северная Осетия', 'NS': 'Новосибирская область', 'NZ': 'Нижегородская область',
            'OB': 'Оренбургская область', 'OL': 'Орловская область', 'OM': 'Омская область',
            'PE': 'Пермский край', 'PR': 'Приморский край', 'PS': 'Псковская область',
            'PZ': 'Пензенская область', 'RK': 'Республика Крым', 'RO': 'Ростовская область',
            'RZ': 'Рязанская область', 'SA': 'Самарская область', 'SK': 'Республика Саха (Якутия)',
            'SL': 'Сахалинская область', 'SM': 'Смоленская область', 'SR': 'Саратовская область',
            'ST': 'Ставропольский край', 'SV': 'Свердловская область', 'TB': 'Тамбовская область',
            'TL': 'Тульская область', 'TO': 'Томская область', 'TT': 'Республика Татарстан',
            'TU': 'Республика Тыва', 'TV': 'Тверская область', 'TY': 'Тюменская область',
            'UD': 'Удмуртская Республика', 'UL': 'Ульяновская область', 'VG': 'Волгоградская область',
            'VL': 'Владимирская область', 'VO': 'Вологодская область', 'VR': 'Воронежская область',
            'YN': 'Ямало-Ненецкий автономный округ', 'YS': 'Ярославская область', 'YV': 'Еврейская автономная область',
            'ZK': 'Забайкальский край', 'ZO': 'Запорожская область'
        }

    def _compute_base_planfact_aggregations(self, data, region_col):
        """Вычисляет базовые агрегации для вкладки ПланФакт"""
        
        # Уникальные значения
        all_dsm = sorted(data['DSM'].dropna().unique()) if 'DSM' in data.columns else []
        all_asm = sorted(data['ASM'].dropna().unique()) if 'ASM' in data.columns else []
        all_clients = sorted(data['Клиент'].dropna().unique()) if 'Клиент' in data.columns else []
        
        # Регионы
        if region_col in data.columns:
            unique_codes = data[region_col].dropna().unique()
            region_map = {}
            regions_display = []
            for code in unique_codes:
                long_name = self._get_long_region(code)
                region_map[long_name] = code
                regions_display.append(long_name)
            regions_display.sort()
        else:
            region_map = {}
            regions_display = []
        
        return {
            'raw_data': data.copy(),
            'all_dsm': all_dsm,
            'all_asm': all_asm,
            'all_clients': all_clients,
            'region_map': region_map,
            'regions_display': regions_display
        }

    def _apply_planfact_filters(self, data, dsm_selected, dsm_mode, asm_selected, asm_mode,region_selected, region_mode, client_selected, client_mode, region_col):
        """Применяет фильтры к данным"""
        filtered = data.copy()
        
        # DSM
        if dsm_selected:
            if dsm_mode == 'Включить':
                filtered = filtered[filtered['DSM'].isin(dsm_selected)]
            else:
                filtered = filtered[~filtered['DSM'].isin(dsm_selected)]
        
        # ASM
        if asm_selected:
            if asm_mode == 'Включить':
                filtered = filtered[filtered['ASM'].isin(asm_selected)]
            else:
                filtered = filtered[~filtered['ASM'].isin(asm_selected)]
        
        # Регион
        if region_selected:
            if region_mode == 'Включить':
                filtered = filtered[filtered[region_col].isin(region_selected)]
            else:
                filtered = filtered[~filtered[region_col].isin(region_selected)]
        
        # Клиент
        if client_selected:
            if client_mode == 'Включить':
                filtered = filtered[filtered['Клиент'].isin(client_selected)]
            else:
                filtered = filtered[~filtered['Клиент'].isin(client_selected)]
        
        return filtered

    def _compute_base_region_aggregations(self, data, region_col):
        """Вычисляет базовые агрегации для вкладки Регионы"""
        
        # Уникальные значения
        all_dsm = sorted(data['DSM'].dropna().unique()) if 'DSM' in data.columns else []
        all_asm = sorted(data['ASM'].dropna().unique()) if 'ASM' in data.columns else []
        all_clients = sorted(data['Клиент'].dropna().unique()) if 'Клиент' in data.columns else []
        
        # Регионы
        if region_col in data.columns:
            unique_codes = data[region_col].dropna().unique()
            region_map = {}
            regions_display = []
            for code in unique_codes:
                long_name = self._get_long_region(code)
                region_map[long_name] = code
                regions_display.append(long_name)
            regions_display.sort()
        else:
            region_map = {}
            regions_display = []
        
        return {
            'raw_data': data.copy(),
            'all_dsm': all_dsm,
            'all_asm': all_asm,
            'all_clients': all_clients,
            'region_map': region_map,
            'regions_display': regions_display
        }

    def _compute_base_dsm_aggregations(self, data, region_col):
        """Вычисляет базовые агрегации для вкладки DSM"""
        
        # Уникальные значения
        all_dsm = sorted(data['DSM'].dropna().unique()) if 'DSM' in data.columns else []
        all_asm = sorted(data['ASM'].dropna().unique()) if 'ASM' in data.columns else []
        all_clients = sorted(data['Клиент'].dropna().unique()) if 'Клиент' in data.columns else []
        all_projects = sorted(data['Проект'].dropna().unique()) if 'Проект' in data.columns else []
        all_waves = sorted(data['Волна'].dropna().unique()) if 'Волна' in data.columns else []
        
        # Регионы
        if region_col in data.columns:
            unique_codes = data[region_col].dropna().unique()
            region_map = {}
            regions_display = []
            for code in unique_codes:
                long_name = self._get_long_region(code)
                region_map[long_name] = code
                regions_display.append(long_name)
            regions_display.sort()
        else:
            region_map = {}
            regions_display = []
        
        return {
            'raw_data': data.copy(),
            'all_dsm': all_dsm,
            'all_asm': all_asm,
            'all_clients': all_clients,
            'all_projects': all_projects,
            'all_waves': all_waves,
            'region_map': region_map,
            'regions_display': regions_display
        }

    def _apply_region_filters(self, data, dsm_selected, dsm_mode, asm_selected, asm_mode,
                              region_selected, region_mode, client_selected, client_mode, region_col):
        """Применяет фильтры к данным для вкладки Регионы"""
        filtered = data.copy()
        
        # DSM
        if dsm_selected:
            if dsm_mode == 'Включить':
                filtered = filtered[filtered['DSM'].isin(dsm_selected)]
            else:
                filtered = filtered[~filtered['DSM'].isin(dsm_selected)]
        
        # ASM
        if asm_selected:
            if asm_mode == 'Включить':
                filtered = filtered[filtered['ASM'].isin(asm_selected)]
            else:
                filtered = filtered[~filtered['ASM'].isin(asm_selected)]
        
        # Регион
        if region_selected:
            if region_mode == 'Включить':
                filtered = filtered[filtered[region_col].isin(region_selected)]
            else:
                filtered = filtered[~filtered[region_col].isin(region_selected)]
        
        # Клиент
        if client_selected:
            if client_mode == 'Включить':
                filtered = filtered[filtered['Клиент'].isin(client_selected)]
            else:
                filtered = filtered[~filtered['Клиент'].isin(client_selected)]
        
        return filtered
    

    def _apply_dsm_filters(self, data, dsm_selected, dsm_mode, asm_selected, asm_mode,
                           client_selected, client_mode, region_selected, region_mode, region_col):
        """Применяет фильтры к данным для вкладки DSM"""
        filtered = data.copy()
        
        # DSM
        if dsm_selected:
            if dsm_mode == 'Включить':
                filtered = filtered[filtered['DSM'].isin(dsm_selected)]
            else:
                filtered = filtered[~filtered['DSM'].isin(dsm_selected)]
        
        # ASM
        if asm_selected:
            if asm_mode == 'Включить':
                filtered = filtered[filtered['ASM'].isin(asm_selected)]
            else:
                filtered = filtered[~filtered['ASM'].isin(asm_selected)]
        
        # Клиент
        if client_selected:
            if client_mode == 'Включить':
                filtered = filtered[filtered['Клиент'].isin(client_selected)]
            else:
                filtered = filtered[~filtered['Клиент'].isin(client_selected)]
        
        # Регион
        if region_selected:
            if region_mode == 'Включить':
                filtered = filtered[filtered[region_col].isin(region_selected)]
            else:
                filtered = filtered[~filtered[region_col].isin(region_selected)]
        
        return filtered
                               
    
    def _get_long_region(self, short_code):
        """Преобразует короткий код региона в длинное название"""
        if pd.isna(short_code) or short_code == '':
            return short_code
        return self.region_mapping.get(str(short_code).strip().upper(), short_code)

    # def create_project_summary(self, df):
    #     """
    #     Агрегация данных по проектам
    #     Одна строка = один проект
    #     """
    #     if df is None or df.empty:
    #         return pd.DataFrame()
        
    #     # Проверяем наличие колонки 'Проект'
    #     project_col = 'Проект'
    #     if project_col not in df.columns:
    #         st.error(f"❌ В данных нет колонки '{project_col}'")
    #         return pd.DataFrame()
        
    #     # Список колонок для агрегации
    #     agg_columns = {
    #         'План проекта, шт.': 'sum',
    #         'План на дату, шт.': 'sum',
    #         'Факт проекта, шт.': 'sum',
    #         'Факт на дату, шт.': 'sum',
    #         'Длительность': 'first',
    #         'Дата старта': 'first',
    #         'Дата финиша': 'first',
    #         'Клиент': 'first',
    #         'ПО': 'first',
    #         'Дней до конца проекта': 'first',
    #         'Утилизация тайминга, %': 'first',
    #         'Ср. план на день для 100% плана': 'sum'
    #     }
        
    #     # Только существующие колонки
    #     existing_agg = {k: v for k, v in agg_columns.items() if k in df.columns}
        
    #     # Группируем по проекту
    #     project_agg = df.groupby(project_col).agg(existing_agg).reset_index()
        
    #     # 1. План/Факт на дату,% (было Исполнение проекта,%)
    #     project_agg['План/Факт на дату,%'] = 0.0
    #     mask_plan = project_agg['План на дату, шт.'] > 0
    #     if mask_plan.any():
    #         project_agg.loc[mask_plan, 'План/Факт на дату,%'] = (
    #             project_agg.loc[mask_plan, 'Факт на дату, шт.'] / 
    #             project_agg.loc[mask_plan, 'План на дату, шт.'] * 100
    #         ).round(1)
        
    #     # 2. △План/Факт на дату, шт (исправленная формула: Факт - План)
    #     project_agg['△План/Факт на дату, шт'] = (
    #         project_agg['Факт на дату, шт.'] - project_agg['План на дату, шт.']
    #     ).round(1)
        
    #     # 3. △План/Факт на дату, % (исправленная формула)
    #     project_agg['△План/Факт на дату, %'] = 0.0
    #     if mask_plan.any():
    #         project_agg.loc[mask_plan, '△План/Факт на дату, %'] = (
    #             (project_agg.loc[mask_plan, 'Факт на дату, шт.'] / 
    #              project_agg.loc[mask_plan, 'План на дату, шт.']) - 1
    #         ).round(3) * 100
        
    #     # 4. Исполнение проекта,% (было %ПФ проекта)
    #     project_agg['План/Факт проекта,%'] = 0.0
    #     mask_project_plan = project_agg['План проекта, шт.'] > 0
    #     if mask_project_plan.any():
    #         project_agg.loc[mask_project_plan, 'План/Факт проекта,%'] = (
    #             project_agg.loc[mask_project_plan, 'Факт проекта, шт.'] / 
    #             project_agg.loc[mask_project_plan, 'План проекта, шт.'] * 100
    #         ).round(1)
        
    #     # 5. Прогноз на месяц, шт.
    #     if 'plan_calc_params' in st.session_state:
    #         days_in_period = (st.session_state['plan_calc_params']['end_date'] - 
    #                         st.session_state['plan_calc_params']['start_date']).days + 1
    #     else:
    #         days_in_period = 12
            
    #     project_agg['Прогноз на месяц, шт.'] = (
    #         project_agg['Факт на дату, шт.'] / days_in_period * 28
    #     ).round(1)
        
    #     # 6. Фокус
    #     project_agg['Фокус'] = 'Нет'
    #     if all(col in project_agg.columns for col in ['План/Факт проекта,%', 'Утилизация тайминга, %']):
    #         mask_focus = (
    #             (project_agg['План/Факт проекта,%'] < 80) & 
    #             (project_agg['Утилизация тайминга, %'] > 80) & 
    #             (project_agg['Утилизация тайминга, %'] < 100)
    #         )
    #         project_agg.loc[mask_focus, 'Фокус'] = 'Да'
        
    #     # Сортируем по План/Факт на дату,%
    #     project_agg = project_agg.sort_values('План/Факт на дату,%', ascending=True)
        
    #     return project_agg
    
    def create_planfact_tab(self, data, hierarchy_df=None):
        """Создает вкладку ПланФакт на дату с фильтрами в форме"""
        if data is None or data.empty:
            st.warning("⚠️ Нет данных для отчета")
            return
        
        st.subheader("📊 Сводка по проектам")
        
        # Переименовываем колонки
        rename_cols = {'ЗОД': 'DSM', 'АСС': 'ASM', 'ЭМ': 'RS'}
        data = data.rename(columns=rename_cols)
        
        region_col = 'Регион'
        if 'Регион short' in data.columns and 'Регион' not in data.columns:
            region_col = 'Регион short'
        
        # ============================================
        # 1. БАЗОВЫЕ АГРЕГАЦИИ (один раз за сессию)
        # ============================================
        
        # Проверяем, изменились ли данные
        data_hash = hash(data.values.tobytes()) if not data.empty else 0
        
        if 'planfact_base_data' not in st.session_state or st.session_state.get('planfact_data_hash') != data_hash:
            # Вычисляем базовые агрегации
            base_agg = self._compute_base_planfact_aggregations(data, region_col)
            st.session_state.planfact_base_data = base_agg
            st.session_state.planfact_data_hash = data_hash
            st.session_state.planfact_filtered_data = None  # сбрасываем фильтры
        
        base_data = st.session_state.planfact_base_data
        
        # ============================================
        # 2. ФИЛЬТРЫ В ФОРМЕ (без rerun при выборе)
        # ============================================
        
        with st.form("planfact_filters_form"):
            
            # Получаем уникальные значения из базовых данных
            all_dsm = base_data['all_dsm']
            all_asm = base_data['all_asm']
            all_clients = base_data['all_clients']
            all_regions_display = base_data['regions_display']
            region_map = base_data['region_map']
            
            st.markdown("### 🔍 Фильтры")
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.markdown("**DSM**")
                dsm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="planfact_dsm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('planfact_dsm_mode', 'Включить') == 'Включить' else 1
                )
                # Читаем значение из session_state (не присваиваем)
                dsm_mode = st.session_state.planfact_dsm_mode
                
                dsm_selected = st.multiselect(
                    "Выбрать DSM",
                    all_dsm,
                    key="planfact_dsm_values",
                    default=[]
                )
            
            with col2:
                st.markdown("**ASM**")
                asm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="planfact_asm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('planfact_asm_mode', 'Включить') == 'Включить' else 1
                )
                asm_mode = st.session_state.planfact_asm_mode
                
                
                asm_options = all_asm
                asm_selected = st.multiselect(
                    "Выбрать ASM",
                    asm_options,
                    key="planfact_asm_values",
                    default=[]
                )
            
            with col3:
                st.markdown("**Регион**")
                region_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="planfact_region_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('planfact_region_mode', 'Включить') == 'Включить' else 1
                )
                region_mode = st.session_state.planfact_region_mode
                
                region_selected_display = st.multiselect(
                    "Выбрать регион",
                    all_regions_display,
                    key="planfact_region_values",
                    default=[]
                )
                region_selected = [region_map.get(name, name) for name in region_selected_display]
            
            with col4:
                st.markdown("**Клиент**")
                client_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="planfact_client_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('planfact_client_mode', 'Включить') == 'Включить' else 1
                )
                client_mode = st.session_state.planfact_client_mode
                
                # Ограничиваем клиентов выбранными фильтрами
                client_filtered = all_clients
                # if dsm_selected:
                #     client_filtered = [c for c in client_filtered if c in dsm_selected]
                
                client_selected = st.multiselect(
                    "Выбрать клиента",
                    client_filtered,
                    key="planfact_client_values",
                    default=[]
                )
            
            st.markdown("---")
            
            # КНОПКА ПРИМЕНЕНИЯ ФИЛЬТРОВ
            apply_filters = st.form_submit_button(
                "✅ Применить фильтры",
                type="primary",
                use_container_width=True,
                key="planfact_apply_filters_btn"
            )
        
        # ============================================
        # 3. ПРИМЕНЯЕМ ФИЛЬТРЫ (только по кнопке)
        # ============================================
        
        if apply_filters:
            filtered_data = self._apply_planfact_filters(
                base_data['raw_data'],
                dsm_selected, st.session_state.planfact_dsm_mode,
                asm_selected, st.session_state.planfact_asm_mode,
                region_selected, st.session_state.planfact_region_mode,
                client_selected, st.session_state.planfact_client_mode,
                region_col
            )
            st.session_state.planfact_filtered_data = filtered_data
        
        # Берем данные для отображения
        if st.session_state.planfact_filtered_data is not None:
            display_data = st.session_state.planfact_filtered_data
        else:
            display_data = base_data['raw_data']

        # ============================================
        # ФИЛЬТР ПО КОЛОНКЕ "ПРОДЛЕНИЕ"
        # ============================================
        if st.session_state.get('planfact_include_prodlenie', False):
            if 'Продление' in display_data.columns:
                display_data = display_data[display_data['Продление'] == 1]
            else:
                st.warning("⚠️ Колонка 'Продление' не найдена в данных")
        # ============================================
        
        # ============================================
        # 4. РАЗВЕРТКА И ОТОБРАЖЕНИЕ
        # ============================================
        
        st.subheader("📊 Детализация")
        
        col1, col2, col3, col4, col5, col6, col7 = st.columns(7)
        with col1:
            show_project = st.checkbox("Код проекта", key='planfact_show_project')
        with col2:
            show_wave = st.checkbox("Волна", key='planfact_show_wave')
        with col3:
            show_regions = st.checkbox("Регионы", key='planfact_show_regions')
        with col4:
            show_dsm = st.checkbox("DSM", key='planfact_show_dsm')
        with col5:
            show_asm = st.checkbox("ASM", key='planfact_show_asm')
        with col6:
            show_rs = st.checkbox("RS", key='planfact_show_rs')
        with col7:
            show_po = st.checkbox("ПО", key='planfact_show_po')
        
        # Формируем groupby в зависимости от чек-боксов
        group_cols = ['Клиент']
        
        if show_project and 'Проект' in display_data.columns:
            group_cols.append('Проект')
        if show_wave and 'Волна' in display_data.columns:
            group_cols.append('Волна')
        if show_regions and region_col in display_data.columns:
            group_cols.append(region_col)
        if show_dsm and 'DSM' in display_data.columns:
            group_cols.append('DSM')
        if show_asm and 'ASM' in display_data.columns:
            group_cols.append('ASM')
        if show_rs and 'RS' in display_data.columns:
            group_cols.append('RS')
        if show_po and 'ПО' in display_data.columns:
            group_cols.append('ПО')

        # Рассчитываем фокус на уровне волны ДО агрегации
        display_data = self.calculate_focus(display_data, aggregation_level='wave')
        
        # Агрегируем для отображения
        agg_columns = {
            'План проекта, шт.': 'sum',
            'План на дату, шт.': 'sum',
            'Факт проекта, шт.': 'sum',
            'Факт на дату, шт.': 'sum',
            'Длительность': 'first',
            'Дата старта': 'first',
            'Дата финиша': 'first',
            'Дата старта_гугл': 'first',
            'Дата финиша_гугл': 'first',
            'Коэффициент месяца': 'first',
            'Метод подбора дат': 'first',
            'Дней до конца проекта': 'first',
            'Прогноз, шт.': 'sum',
            'Утилизация тайминга, %': 'first',
            'Ср. план на день для 100% плана': 'sum',
            'Фокус': 'first',
            'Оплата план': 'sum',
            'plan_payment_per_visit': 'first',
            'Оплата факт': 'sum',
            'Оплата_поручено': 'sum',
            'Факт проекта_поручено, шт.': 'sum',
            'Факт проекта_не_поручено, шт.': 'sum',
            'Оплата план средн., руб.': 'first',
            'Оплата факт средн., руб.': 'first',
            'Оплата план-факт средн., руб.': 'first',
            'Оплата факт/план средн., %': 'first',
            'Оплата средн. в динамике, руб.': 'first',
            'Оплата средн. прогноз, руб.': 'first',
            'Клиент_дата_старта': 'first',
            'Клиент_дата_финиша': 'first',
            'Клиент_длительность': 'first',
            'Продление': 'first',
        }
        
        existing_agg = {k: v for k, v in agg_columns.items() if k in display_data.columns}

        # ВСЕГДА группируем (даже если group_cols == ['Клиент'])
        project_data = display_data.groupby(group_cols).agg(existing_agg).reset_index()

        # ============================================
        # 4.5. ПОДМЕНА ДАТ НА УРОВНЕ КЛИЕНТА (только для выгрузки)
        # ============================================
        if group_cols == ['Клиент']:
            if 'Клиент_дата_старта' in project_data.columns:
                project_data['Дата старта'] = project_data['Клиент_дата_старта']
                project_data['Дата финиша'] = project_data['Клиент_дата_финиша']
                project_data['Длительность'] = project_data['Клиент_длительность']

        # === ПЕРЕСЧЕТ ОПЛАТА ПЛАН СРЕДН. ПОСЛЕ АГРЕГАЦИИ ===
        if 'Оплата план' in project_data.columns and 'План проекта, шт.' in project_data.columns:
            mask_plan_positive = project_data['План проекта, шт.'] > 0
            project_data['Оплата план средн., руб.'] = 0.0
            if mask_plan_positive.any():
                project_data.loc[mask_plan_positive, 'Оплата план средн., руб.'] = (
                    project_data.loc[mask_plan_positive, 'Оплата план'] / 
                    project_data.loc[mask_plan_positive, 'План проекта, шт.']
                ).round(2)

        # === ПЕРЕСЧЕТ ОПЛАТА ФАКТ СРЕДН. ПОСЛЕ АГРЕГАЦИИ (ВСЕГДА) ===
        if 'Оплата факт' in project_data.columns and 'Факт проекта, шт.' in project_data.columns:
            mask_fact_positive = project_data['Факт проекта, шт.'] > 0
            project_data['Оплата факт средн., руб.'] = 0.0
            if mask_fact_positive.any():
                project_data.loc[mask_fact_positive, 'Оплата факт средн., руб.'] = (
                    project_data.loc[mask_fact_positive, 'Оплата факт'] / 
                    project_data.loc[mask_fact_positive, 'Факт проекта, шт.']
                ).round(2)
        
        # Определяем колонку прогноза
        forecast_col = None
        if 'Прогноз, шт' in project_data.columns:
            forecast_col = 'Прогноз, шт'
        elif 'Прогноз, шт.' in project_data.columns:
            forecast_col = 'Прогноз, шт.'
        
        # Метрика 1: Оплата план-факт средн., руб.
        if 'Оплата план средн., руб.' in project_data.columns and 'Оплата факт средн., руб.' in project_data.columns:
            project_data['Оплата план-факт средн., руб.'] = (
                project_data['Оплата план средн., руб.'] - project_data['Оплата факт средн., руб.']
            ).round(2)
        
        # Метрика 2: Оплата факт/план средн., %
        if 'Оплата план средн., руб.' in project_data.columns and 'Оплата факт средн., руб.' in project_data.columns:
            mask = project_data['Оплата план средн., руб.'] > 0
            project_data['Оплата факт/план средн., %'] = 0.0
            if mask.any():
                project_data.loc[mask, 'Оплата факт/план средн., %'] = (
                    project_data.loc[mask, 'Оплата факт средн., руб.'] / 
                    project_data.loc[mask, 'Оплата план средн., руб.'] * 100
                ).round(1)
        
        # Метрика 3: Оплата средн. в динамике, руб.
        if forecast_col and 'Оплата план средн., руб.' in project_data.columns and 'Оплата факт средн., руб.' in project_data.columns:
            project_data['Оплата средн. в динамике, руб.'] = (
                (project_data['Оплата план средн., руб.'] - project_data['Оплата факт средн., руб.']) * 
                project_data[forecast_col]
            ).round(2)
        
        # Метрика 4: Оплата средн. прогноз, руб.
        if 'Оплата план средн., руб.' in project_data.columns and 'Оплата факт средн., руб.' in project_data.columns and 'План проекта, шт.' in project_data.columns:
            project_data['Оплата средн. прогноз, руб.'] = (
                (project_data['Оплата план средн., руб.'] - project_data['Оплата факт средн., руб.']) * 
                project_data['План проекта, шт.']
            ).round(2)
        
        # ========== ДОБАВЛЕНИЕ КОЛОНОК ДЛЯ КРАТКОГО ОТЧЕТА ==========
        # 1. Прогноз, шт - используем существующий расчет из _calculate_metrics
        if 'Прогноз, шт' not in project_data.columns and 'Прогноз, шт.' in project_data.columns:
            project_data['Прогноз, шт'] = project_data['Прогноз, шт.']
        
        # 2. Прогноз ВП, % - рассчитываем если есть прогноз и план
        if 'Прогноз ВП, %' not in project_data.columns:
            if 'Прогноз, шт' in project_data.columns and 'План проекта, шт.' in project_data.columns:
                mask = project_data['План проекта, шт.'] > 0
                project_data['Прогноз ВП, %'] = 0.0
                project_data.loc[mask, 'Прогноз ВП, %'] = (
                    project_data.loc[mask, 'Прогноз, шт'] / 
                    project_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
        
        # 3. Отклонение на дату, шт.
        if 'Отклонение на дату, шт.' not in project_data.columns:
            if 'Факт проекта, шт.' in project_data.columns and 'План на дату, шт.' in project_data.columns:
                project_data['Отклонение на дату, шт.'] = (
                    project_data['Факт проекта, шт.'] - project_data['План на дату, шт.']
                ).round(1)

        # 4. Факт ВП, % - рассчитываем из фактических данных
        if 'Факт ВП, %' not in project_data.columns:
            if 'Факт проекта, шт.' in project_data.columns and 'План проекта, шт.' in project_data.columns:
                mask = project_data['План проекта, шт.'] > 0
                project_data['Факт ВП, %'] = 0.0
                project_data.loc[mask, 'Факт ВП, %'] = (
                    project_data.loc[mask, 'Факт проекта, шт.'] / 
                    project_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
                
        # ============================================================
        
        # Расчет средней оплаты
        if 'Оплата факт' in project_data.columns and 'Факт проекта, шт.' in project_data.columns:
            mask = project_data['Факт проекта, шт.'] > 0
            project_data['Оплата факт средн., руб.'] = 0.0
            project_data.loc[mask, 'Оплата факт средн., руб.'] = (
                project_data.loc[mask, 'Оплата факт'] / project_data.loc[mask, 'Факт проекта, шт.']
            ).round(2)
            project_data = project_data.drop('Оплата факт', axis=1)

        # Расчет средней оплаты для порученных
        if 'Оплата_поручено' in project_data.columns and 'Факт проекта_поручено, шт.' in project_data.columns:
            mask_assigned = project_data['Факт проекта_поручено, шт.'] > 0
            project_data['Оплата поручено средн., руб.'] = 0.0
            project_data.loc[mask_assigned, 'Оплата поручено средн., руб.'] = (
                project_data.loc[mask_assigned, 'Оплата_поручено'] / project_data.loc[mask_assigned, 'Факт проекта_поручено, шт.']
            ).round(2)

        # === СРЕДНИЙ ПЛАН НА ДЕНЬ ДЛЯ 100% ПЛАНА ===
        remaining_plan = project_data['План проекта, шт.'] - project_data['Факт проекта, шт.']
        remaining_plan = remaining_plan.clip(lower=0)
        days_left = project_data['Дней до конца проекта'].replace(0, 1)
        
        project_data['Ср. план на день для 100% плана'] = (
            np.ceil(remaining_plan / days_left)
        ).astype(int)
        # Преобразуем коды регионов в длинные названия
        if 'Регион' in project_data.columns:
            project_data['Регион'] = project_data['Регион'].apply(self._get_long_region)
        elif region_col in project_data.columns and region_col != 'Регион':
            project_data[region_col] = project_data[region_col].apply(self._get_long_region)
            
        # Добавляем вычисляемые метрики
        mask_plan = project_data['План на дату, шт.'] > 0
        project_data['План/Факт на дату,%'] = 0.0
        if mask_plan.any():
            project_data.loc[mask_plan, 'План/Факт на дату,%'] = (
                project_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                project_data.loc[mask_plan, 'План на дату, шт.'] * 100
            ).round(1)
        
        mask_project_plan = project_data['План проекта, шт.'] > 0
        project_data['План/Факт проекта,%'] = 0.0
        if mask_project_plan.any():
            project_data.loc[mask_project_plan, 'План/Факт проекта,%'] = (
                project_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                project_data.loc[mask_project_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        project_data['△План/Факт на дату, шт'] = (
            project_data['Факт на дату, шт.'] - project_data['План на дату, шт.']
        ).round(1)
        
        project_data['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            project_data.loc[mask_plan, '△План/Факт на дату, %'] = (
                (project_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                 project_data.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100

        # △План/Факт проекта, шт (Факт - План)
        project_data['△План/Факт проекта, шт'] = (
            project_data['Факт проекта, шт.'] - project_data['План проекта, шт.']
        ).round(1)
        
        # △План/Факт проекта, %
        mask_project_plan = project_data['План проекта, шт.'] > 0
        project_data['△План/Факт проекта, %'] = 0.0
        if mask_project_plan.any():
            project_data.loc[mask_project_plan, '△План/Факт проекта, %'] = (
                (project_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                 project_data.loc[mask_project_plan, 'План проекта, шт.']) - 1
            ).round(3) * 100
        
        
        # KPI
        st.markdown("### 📊 Ключевые показатели")
        
        col_kpi1, col_kpi2, col_kpi3, col_checkbox1, col_checkbox2, col_checkbox3 = st.columns([1, 1, 1, 0.35, 0.35, 0.45])
        with col_checkbox1:
            include_prodata = st.checkbox("📊 Продата", key="planfact_include_prodata")
        with col_checkbox2:
            include_prodlenie = st.checkbox("🔄 Продление", key="planfact_include_prodlenie")
        with col_checkbox3:
            extended_report = st.checkbox("📋 Расширенный отчет", key="planfact_extended_report")
        
        prodata_df = st.session_state.cleaned_data.get('prodata_processed', None)
        
        prodata_plan_total = 0
        prodata_fact_total = 0
        prodata_plan_date_total = 0
        prodata_fact_date_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'План проекта, шт.' in prodata_df.columns:
                prodata_plan_total = prodata_df['План проекта, шт.'].sum()
            if 'Факт проекта, шт.' in prodata_df.columns:
                prodata_fact_total = prodata_df['Факт проекта, шт.'].sum()
            if 'План на дату, шт.' in prodata_df.columns:
                prodata_plan_date_total = prodata_df['План на дату, шт.'].sum()
            if 'Факт на дату, шт.' in prodata_df.columns:
                prodata_fact_date_total = prodata_df['Факт на дату, шт.'].sum()
        
        # Рассчитываем общие значения
        plan_total = project_data['План проекта, шт.'].sum() if 'План проекта, шт.' in project_data.columns else 0
        fact_total = project_data['Факт проекта, шт.'].sum() if 'Факт проекта, шт.' in project_data.columns else 0
        plan_date_total = project_data['План на дату, шт.'].sum() if 'План на дату, шт.' in project_data.columns else 0
        fact_date_total = project_data['Факт на дату, шт.'].sum() if 'Факт на дату, шт.' in project_data.columns else 0
        assigned_total = project_data['Факт проекта_поручено, шт.'].sum() if 'Факт проекта_поручено, шт.' in project_data.columns else 0
        
        if include_prodata:
            plan_total += prodata_plan_total
            fact_total += prodata_fact_total
            plan_date_total += prodata_plan_date_total
            fact_date_total += prodata_fact_date_total
        
        # Отклонение на дату, шт. (Факт проекта - План на дату)
        deviation = fact_total - plan_date_total
        
        # Проценты
        pf_percent = (fact_total / plan_total * 100) if plan_total > 0 else 0
        
        # Расчет прогноза ВП по всем проектам
        if 'Прогноз, шт.' in project_data.columns:
            forecast_total = project_data['Прогноз, шт.'].sum()
        else:
            forecast_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'Прогноз, шт.' in prodata_df.columns:
                forecast_total += prodata_df['Прогноз, шт.'].sum()
        
        forecast_percent = (forecast_total / plan_total * 100) if plan_total > 0 else 0
        
        # РЯД 1: План проекта, Факт проекта, Факт ВП, %
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("📊 План проекта", f"{plan_total:,.0f} шт")
        with col2:
            st.metric("✅ Факт проекта", f"{fact_total:,.0f} шт")
        with col3:
            st.metric("🎯 Факт ВП, %", f"{pf_percent:.1f}%")
        
        # РЯД 2: Отклонение, Факт поручено, Прогноз ВП, %
        col4, col5, col6 = st.columns(3)
        with col4:
            st.metric("📉 Отклонение на дату, шт.", f"{deviation:+,.0f}")
        with col5:
            st.metric("📋 Факт поручено, шт", f"{assigned_total:,.0f}")
        with col6:
            st.metric("🔮 Прогноз ВП, %", f"{forecast_percent:.1f}%")
        
        # Отображаем таблицу
        display_cols = ['Клиент']
        
        # Добавляем колонки развертки в зависимости от чек-боксов
        if show_project and 'Проект' in project_data.columns:
            display_cols.append('Проект')
        if show_wave and 'Волна' in project_data.columns:
            display_cols.append('Волна')
        if show_regions and region_col in project_data.columns:
            display_cols.append(region_col)
        if show_dsm and 'DSM' in project_data.columns:
            display_cols.append('DSM')
        if show_asm and 'ASM' in project_data.columns:
            display_cols.append('ASM')
        if show_rs and 'RS' in project_data.columns:
            display_cols.append('RS')
        if show_po and 'ПО' in project_data.columns:
            display_cols.append('ПО')
        
        # Колонки, которые показываются всегда
        always_show = [
            'План проекта, шт.', 
            'Факт проекта, шт.',
            'План на дату, шт.',
            'Факт на дату, шт.',
            'План/Факт проекта,%',
            '△План/Факт проекта, шт',
            '△План/Факт проекта, %',
            'План/Факт на дату,%',
            '△План/Факт на дату, шт',
            '△План/Факт на дату, %',
            'Фокус',
            'Прогноз на месяц, шт.',
            'Длительность',
            'Дней до конца проекта',
            'Утилизация тайминга, %',
            'Ср. план на день для 100% плана',
            'Метод подбора дат',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.' 
        ]
        
        # Добавляем всегда показываемые колонки, если они есть в данных
        # Колонки-группы: только то, что выбрано чек-боксами «Детализация»
        group_cols_ordered = [c for c in display_cols if c in project_data.columns]

        # Краткий отчёт: 8 метрик
        brief_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата финиша',
            'Факт ВП, %',
            'Отклонение на дату, шт.',
            'Прогноз ВП, %',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
        ]

        # Расширенный отчёт: 22 метрики
        extended_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата старта',
            'Дата финиша',
            'Длительность',
            'Дней до конца проекта',
            'План на дату, шт.',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            '△План/Факт проекта, шт',
            'Факт ВП, %',
            'Прогноз ВП, %',
            'Прогноз, шт.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата поручено средн., руб.',
            'Кол-во RS',
            'Кол-во анкет на 1 RS, шт.',
            'Кол-во ТП',
            'Кол-во анкет на 1 ТП, шт.',
        ]

        # Заглушки для колонок, которых нет в данных (пишутся в project_data → попадут в Excel)
        if 'Кол-во RS' not in project_data.columns:
            project_data['Кол-во RS'] = ''
        if 'Кол-во анкет на 1 RS, шт.' not in project_data.columns:
            project_data['Кол-во анкет на 1 RS, шт.'] = ''
        if 'Кол-во ТП' not in project_data.columns:
            project_data['Кол-во ТП'] = '—'
        if 'Кол-во анкет на 1 ТП, шт.' not in project_data.columns:
            project_data['Кол-во анкет на 1 ТП, шт.'] = '—'

        metric_cols = extended_metrics if extended_report else brief_metrics

        final_cols = group_cols_ordered + [
            c for c in metric_cols
            if c in project_data.columns and c not in group_cols_ordered
        ]

        # ============================================
        # СВЕТОФОР ПО «Прогноз ВП, %» (краткий и расширенный)
        # ============================================
        styled_df = project_data[final_cols].copy()

        # Даты → строка YYYY-MM-DD
        for date_col in ['Дата старта', 'Дата финиша']:
            if date_col in styled_df.columns:
                styled_df[date_col] = pd.to_datetime(styled_df[date_col], errors='coerce').dt.strftime('%Y-%m-%d')

        # Источник для утилизации (в таблицу не выводим)
        if 'Утилизация тайминга, %' in project_data.columns:
            util_series = project_data['Утилизация тайминга, %']
        else:
            util_series = pd.Series([None] * len(project_data), index=project_data.index)

        def _pareto_red_indices(deviation_series, threshold=0.8):
            """Индексы строк, дающих threshold от суммы отрицательных отклонений."""
            s = pd.to_numeric(deviation_series, errors='coerce')
            neg = s[s < 0].abs()
            if neg.empty:
                return set()
            total = neg.sum()
            if total <= 0:
                return set()
            neg_sorted = neg.sort_values(ascending=False)
            cumsum = neg_sorted.cumsum()
            cutoff = total * threshold
            selected = cumsum[cumsum <= cutoff].index
            if len(selected) < len(cumsum):
                selected = selected.union([cumsum.index[len(selected)]])
            return set(selected)

        def _color_forecast(vp_value, util_value):
            try:
                if pd.isna(util_value) or pd.isna(vp_value):
                    return ''
                util = float(util_value)
                vp = float(vp_value)
            except (TypeError, ValueError):
                return ''
            if util < 25:
                return ''
            if 25 <= util < 50:
                return 'color: #D4A017' if vp < 50 else ''
            if 50 <= util < 75:
                return 'color: #E8630A' if vp < 75 else ''
            if 75 <= util < 100:
                return 'color: #B33A1A' if vp < 97 else ''
            if util >= 100:
                return 'color: #2E7D32' if vp >= 100 else 'color: #FF0000'
            return ''

        styler = styled_df.style

        if 'Прогноз ВП, %' in styled_df.columns:
            colors = []
            for idx in styled_df.index:
                vp = styled_df.at[idx, 'Прогноз ВП, %']
                util = util_series.at[idx] if idx in util_series.index else None
                colors.append(_color_forecast(vp, util))

            styler = styler.apply(
                lambda _: colors,
                subset=['Прогноз ВП, %'],
                axis=0
            )

        
        # ============================================
        # СВЕТОФОР ПАРЕТО ПО «Отклонение на дату, шт.»
        # ============================================
        if 'Отклонение на дату, шт.' in styled_df.columns:
            pareto_idx = _pareto_red_indices(styled_df['Отклонение на дату, шт.'])
            pareto_colors = [
                'color: #FF0000' if idx in pareto_idx else ''
                for idx in styled_df.index
            ]
            styler = styler.apply(
                lambda _: pareto_colors,
                subset=['Отклонение на дату, шт.'],
                axis=0
            )

        # Форматирование чисел
        format_dict = {}
        for c in ['Факт ВП, %', 'Прогноз ВП, %', 'План/Факт проекта,%', 'План/Факт на дату,%',
                  '△План/Факт проекта, %', '△План/Факт на дату, %', 'Оплата факт/план средн., %']:
            if c in styled_df.columns:
                format_dict[c] = '{:.1f}'
        for c in ['План проекта, шт.', 'Факт проекта, шт.', 'План на дату, шт.', 'Факт на дату, шт.',
                  'Прогноз, шт.', 'Факт проекта_поручено, шт.', 'Факт проекта_не_поручено, шт.',
                  'Отклонение на дату, шт.', '△План/Факт проекта, шт', 'Ср. план на день для 100% плана']:
            if c in styled_df.columns:
                format_dict[c] = '{:.0f}'
        for c in ['Оплата план средн., руб.', 'Оплата факт средн., руб.', 'Оплата поручено средн., руб.']:
            if c in styled_df.columns:
                format_dict[c] = '{:.2f}'

        styler = styler.format(format_dict, na_rep='')

        st.dataframe(styler, use_container_width=True, hide_index=True)


        # Удаляем лишние колонки перед выгрузкой
        cols_to_drop = ['Оплата_поручено']
        for col in cols_to_drop:
            if col in project_data.columns:
                project_data = project_data.drop(col, axis=1)
                
        # Кнопка скачивания
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            project_data.to_excel(writer, sheet_name='План_факт_проекты', index=False)
        
        st.download_button(
            label="⬇️ Скачать Excel",
            data=output.getvalue(),
            file_name=f"план_факт_проекты_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
        
        # Кнопка скачивания краткого отчета
        brief_cols = [
            'Клиент',
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Факт ВП, %',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Длительность',
            'Дата старта',
            'Дата финиша',
            'Дней до конца проекта',
            'Прогноз, шт',
            'Прогноз ВП, %',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.'
        ]
        
        # Оставляем только существующие колонки
        existing_brief_cols = [col for col in brief_cols if col in project_data.columns]
        brief_report = project_data[existing_brief_cols].copy()
        
        output_brief = BytesIO()
        with pd.ExcelWriter(output_brief, engine='openpyxl') as writer:
            brief_report.to_excel(writer, sheet_name='Краткий_отчет', index=False)
        
        st.download_button(
            label="📊 Скачать краткий отчет",
            data=output_brief.getvalue(),
            file_name=f"краткий_отчет_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary",
            use_container_width=True,
            key="download_brief_planfact" 
        )

        # ============================================
        # СВОДНЫЕ ТАБЛИЦЫ DSM / ASM (внизу вкладки ПФ проекты)
        # Строятся по display_data (с учётом фильтров вкладки)
        # ============================================
        st.markdown("---")
        st.subheader("📊 Сводка по DSM и ASM")

        summary_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Факт ВП, %',
            'Отклонение на дату, шт.',
            'Прогноз ВП, %',
        ]

        def build_summary(df, group_col, label):
            """Строит сводную таблицу по group_col с 5 метриками."""
            if df is None or df.empty or group_col not in df.columns:
                return pd.DataFrame(columns=[label] + summary_metrics)

            df_local = df.copy()
            # Пустые DSM/ASM → '(не указано)'
            df_local[group_col] = df_local[group_col].fillna('(не указано)')

            agg_dict = {}
            if 'План проекта, шт.' in df_local.columns:
                agg_dict['План проекта, шт.'] = 'sum'
            if 'Факт проекта, шт.' in df_local.columns:
                agg_dict['Факт проекта, шт.'] = 'sum'
            if 'План на дату, шт.' in df_local.columns:
                agg_dict['План на дату, шт.'] = 'sum'
            if 'Прогноз, шт.' in df_local.columns:
                agg_dict['Прогноз, шт.'] = 'sum'

            if not agg_dict:
                return pd.DataFrame(columns=[label] + summary_metrics)

            grouped = df_local.groupby(group_col).agg(agg_dict).reset_index()

            grouped['Факт ВП, %'] = 0.0
            if 'Факт проекта, шт.' in grouped.columns and 'План проекта, шт.' in grouped.columns:
                mask = grouped['План проекта, шт.'] > 0
                grouped.loc[mask, 'Факт ВП, %'] = (
                    grouped.loc[mask, 'Факт проекта, шт.'] /
                    grouped.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)

            grouped['Отклонение на дату, шт.'] = 0.0
            if 'Факт проекта, шт.' in grouped.columns and 'План на дату, шт.' in grouped.columns:
                grouped['Отклонение на дату, шт.'] = (
                    grouped['Факт проекта, шт.'] - grouped['План на дату, шт.']
                ).round(1)

            grouped['Прогноз ВП, %'] = 0.0
            if 'Прогноз, шт.' in grouped.columns and 'План проекта, шт.' in grouped.columns:
                mask = grouped['План проекта, шт.'] > 0
                grouped.loc[mask, 'Прогноз ВП, %'] = (
                    grouped.loc[mask, 'Прогноз, шт.'] /
                    grouped.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)

            grouped = grouped.rename(columns={group_col: label})
            grouped = grouped.sort_values(label).reset_index(drop=True)

            result_cols = [label] + [c for c in summary_metrics if c in grouped.columns]
            return grouped[result_cols]

        col_dsm, col_asm = st.columns(2)

        with col_dsm:
            st.markdown("**DSM**")
            dsm_summary = build_summary(display_data, 'DSM', 'DSM')
            if not dsm_summary.empty:
                st.dataframe(
                    dsm_summary,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        'План проекта, шт.': st.column_config.NumberColumn('План проекта, шт.', format="%.0f"),
                        'Факт проекта, шт.': st.column_config.NumberColumn('Факт проекта, шт.', format="%.0f"),
                        'Факт ВП, %': st.column_config.NumberColumn('Факт ВП, %', format="%.1f%%"),
                        'Отклонение на дату, шт.': st.column_config.NumberColumn('Отклонение на дату, шт.', format="%.0f"),
                        'Прогноз ВП, %': st.column_config.NumberColumn('Прогноз ВП, %', format="%.1f%%"),
                    }
                )
            else:
                st.info("Нет данных по DSM")

        with col_asm:
            st.markdown("**ASM**")
            asm_summary = build_summary(display_data, 'ASM', 'ASM')
            if not asm_summary.empty:
                st.dataframe(
                    asm_summary,
                    use_container_width=True,
                    hide_index=True,
                    column_config={
                        'План проекта, шт.': st.column_config.NumberColumn('План проекта, шт.', format="%.0f"),
                        'Факт проекта, шт.': st.column_config.NumberColumn('Факт проекта, шт.', format="%.0f"),
                        'Факт ВП, %': st.column_config.NumberColumn('Факт ВП, %', format="%.1f%%"),
                        'Отклонение на дату, шт.': st.column_config.NumberColumn('Отклонение на дату, шт.', format="%.0f"),
                        'Прогноз ВП, %': st.column_config.NumberColumn('Прогноз ВП, %', format="%.1f%%"),
                    }
                )
            else:
                st.info("Нет данных по ASM")

    def create_region_summary(self, df):
        """
        Агрегация данных по регионам
        Одна строка = один регион
        """
        if df is None or df.empty:
            return pd.DataFrame()
        
        region_col = 'Регион'
        if 'Регион short' in df.columns and 'Регион' not in df.columns:
            region_col = 'Регион short'
        
        if region_col not in df.columns:
            st.error(f"❌ В данных нет колонки региона")
            return pd.DataFrame()
        
        agg_columns = {
            'План проекта, шт.': 'sum',
            'План на дату, шт.': 'sum',
            'Факт проекта, шт.': 'sum',
            'Факт на дату, шт.': 'sum',
            'Длительность': 'mean',
            'Клиент': lambda x: ', '.join(x.dropna().unique()[:3]),
            'Проект': 'nunique',
            'RS': 'nunique',
            'ПО': lambda x: ', '.join(x.dropna().unique()[:3])
        }
        
        existing_agg = {}
        for k, v in agg_columns.items():
            if k in df.columns:
                existing_agg[k] = v
        
        region_agg = df.groupby(region_col).agg(existing_agg).reset_index()
        region_agg = region_agg.rename(columns={region_col: 'Регион'})
        
        rename_map = {'Проект': 'Кол-во проектов', 'RS': 'Кол-во сотрудников'}
        region_agg = region_agg.rename(columns=rename_map)
        
        region_agg['План/Факт на дату,%'] = 0.0
        mask_plan = region_agg['План на дату, шт.'] > 0
        if mask_plan.any():
            region_agg.loc[mask_plan, 'План/Факт на дату,%'] = (
                region_agg.loc[mask_plan, 'Факт на дату, шт.'] / 
                region_agg.loc[mask_plan, 'План на дату, шт.'] * 100
            ).round(1)
        
        region_agg['План/Факт проекта,%'] = 0.0
        mask_project_plan = region_agg['План проекта, шт.'] > 0
        if mask_project_plan.any():
            region_agg.loc[mask_project_plan, 'План/Факт проекта,%'] = (
                region_agg.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                region_agg.loc[mask_project_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        region_agg['△План/Факт на дату, шт'] = (
            region_agg['Факт на дату, шт.'] - region_agg['План на дату, шт.']
        ).round(1)
        
        region_agg['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            region_agg.loc[mask_plan, '△План/Факт на дату, %'] = (
                (region_agg.loc[mask_plan, 'Факт на дату, шт.'] / 
                 region_agg.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100
        
        if 'plan_calc_params' in st.session_state:
            days_in_period = (st.session_state['plan_calc_params']['end_date'] - 
                            st.session_state['plan_calc_params']['start_date']).days + 1
        else:
            days_in_period = 12
            
        region_agg['Прогноз на месяц, шт.'] = (
            region_agg['Факт на дату, шт.'] / days_in_period * 28
        ).round(1)
        
        region_agg = region_agg.sort_values('Регион')
        return region_agg
        
    def create_region_tab(self, data, hierarchy_df=None):
        """Создает вкладку Регионы с фильтрами в форме"""
        if data is None or data.empty:
            st.warning("⚠️ Нет данных для отчета")
            return
        
        st.subheader("📊 Сводка по регионам")
        
        # Переименовываем колонки
        rename_cols = {'ЗОД': 'DSM', 'АСС': 'ASM', 'ЭМ': 'RS'}
        data = data.rename(columns=rename_cols)
        
        region_col = 'Регион'
        if 'Регион short' in data.columns and 'Регион' not in data.columns:
            region_col = 'Регион short'
        
        # ============================================
        # 1. БАЗОВЫЕ АГРЕГАЦИИ (один раз за сессию)
        # ============================================
        
        data_hash = hash(data.values.tobytes()) if not data.empty else 0
        
        if 'region_base_data' not in st.session_state or st.session_state.get('region_data_hash') != data_hash:
            base_agg = self._compute_base_region_aggregations(data, region_col)
            st.session_state.region_base_data = base_agg
            st.session_state.region_data_hash = data_hash
            st.session_state.region_filtered_data = None
        
        base_data = st.session_state.region_base_data
        
        # ============================================
        # 2. ФИЛЬТРЫ В ФОРМЕ
        # ============================================
        
        with st.form("region_filters_form"):
            
            all_dsm = base_data['all_dsm']
            all_asm = base_data['all_asm']
            all_clients = base_data['all_clients']
            all_regions_display = base_data['regions_display']
            region_map = base_data['region_map']
            
            st.markdown("### 🔍 Фильтры")
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.markdown("**DSM**")
                dsm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="region_dsm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('region_dsm_mode', 'Включить') == 'Включить' else 1
                )
                dsm_mode = st.session_state.region_dsm_mode
                
                dsm_selected = st.multiselect(
                    "Выбрать DSM",
                    all_dsm,
                    key="region_dsm_values",
                    default=[]
                )
            
            with col2:
                st.markdown("**ASM**")
                asm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="region_asm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('region_asm_mode', 'Включить') == 'Включить' else 1
                )
                asm_mode = st.session_state.region_asm_mode
                
                
                asm_options = all_asm
                asm_selected = st.multiselect(
                    "Выбрать ASM",
                    asm_options,
                    key="region_asm_values",
                    default=[]
                )
            
            with col3:
                st.markdown("**Регион**")
                region_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="region_region_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('region_region_mode', 'Включить') == 'Включить' else 1
                )
                region_mode = st.session_state.region_region_mode
                
                region_selected_display = st.multiselect(
                    "Выбрать регион",
                    all_regions_display,
                    key="region_region_values",
                    default=[]
                )
                region_selected = [region_map.get(name, name) for name in region_selected_display]
            
            with col4:
                st.markdown("**Клиент**")
                client_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="region_client_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('region_client_mode', 'Включить') == 'Включить' else 1
                )
                client_mode = st.session_state.region_client_mode
                
                client_selected = st.multiselect(
                    "Выбрать клиента",
                    all_clients,
                    key="region_client_values",
                    default=[]
                )
            
            st.markdown("---")
            
            apply_filters = st.form_submit_button(
                "✅ Применить фильтры",
                type="primary",
                use_container_width=True,
                key="region_apply_filters_btn"
            )
        
        # ============================================
        # 3. ПРИМЕНЯЕМ ФИЛЬТРЫ
        # ============================================
        
        if apply_filters:
            filtered_data = self._apply_region_filters(
                base_data['raw_data'],
                dsm_selected, st.session_state.region_dsm_mode,
                asm_selected, st.session_state.region_asm_mode,
                region_selected, st.session_state.region_region_mode,
                client_selected, st.session_state.region_client_mode,
                region_col
            )
            st.session_state.region_filtered_data = filtered_data
        
        if st.session_state.region_filtered_data is not None:
            display_data = st.session_state.region_filtered_data
        else:
            display_data = base_data['raw_data']

        # ============================================
        # ФИЛЬТР ПО КОЛОНКЕ "ПРОДЛЕНИЕ"
        # ============================================
        if st.session_state.get('region_include_prodlenie', False):
            if 'Продление' in display_data.columns:
                display_data = display_data[display_data['Продление'] == 1]
            else:
                st.warning("⚠️ Колонка 'Продление' не найдена в данных")
        # ============================================
        
        # ============================================
        # 4. РАЗВЕРТКА И ОТОБРАЖЕНИЕ
        # ============================================
        
        st.subheader("📊 Детализация")
        
        col1, col2, col3, col4, col5, col6, col7 = st.columns(7)
        with col1:
            show_client = st.checkbox("Клиент", key='region_show_client')
        with col2:
            show_project = st.checkbox("Код проекта", key='region_show_project')
        with col3:
            show_wave = st.checkbox("Волна", key='region_show_wave')
        with col4:
            show_dsm = st.checkbox("DSM", key='region_show_dsm')
        with col5:
            show_asm = st.checkbox("ASM", key='region_show_asm')
        with col6:
            show_rs = st.checkbox("RS", key='region_show_rs')
        with col7:
            show_po = st.checkbox("ПО", key='region_show_po')
        
        # Формируем groupby в зависимости от чек-боксов
        group_cols = ['Регион']
        
        if show_client and 'Клиент' in display_data.columns:
            group_cols.append('Клиент')
        if show_project and 'Проект' in display_data.columns:
            group_cols.append('Проект')
        if show_wave and 'Волна' in display_data.columns:
            group_cols.append('Волна')
        if show_dsm and 'DSM' in display_data.columns:
            group_cols.append('DSM')
        if show_asm and 'ASM' in display_data.columns:
            group_cols.append('ASM')
        if show_rs and 'RS' in display_data.columns:
            group_cols.append('RS')
        if show_po and 'ПО' in display_data.columns:
            group_cols.append('ПО')

        display_data = self.calculate_focus(display_data, aggregation_level='wave')
        # Агрегируем для отображения
        agg_columns = {
            'План проекта, шт.': 'sum',
            'План на дату, шт.': 'sum',
            'Факт проекта, шт.': 'sum',
            'Факт на дату, шт.': 'sum',
            'Длительность': 'first',
            'Дата старта': 'first',
            'Дата финиша': 'first',
            'Дата старта_гугл': 'first',
            'Дата финиша_гугл': 'first',
            'Коэффициент месяца': 'first',
            'Метод подбора дат': 'first',
            'Дней до конца проекта': 'first',
            'Прогноз, шт.': 'sum',
            'Утилизация тайминга, %': 'first',
            'Ср. план на день для 100% плана': 'sum',
            'Фокус': 'first',
            'Оплата план': 'sum',
            'plan_payment_per_visit': 'first',
            'Оплата факт': 'sum',
            'Оплата_поручено': 'sum',
            'Факт проекта_поручено, шт.': 'sum',
            'Факт проекта_не_поручено, шт.': 'sum',
            'Оплата план средн., руб.': 'first',
            'Оплата факт средн., руб.': 'first',
            'Оплата план-факт средн., руб.': 'first',
            'Оплата факт/план средн., %': 'first',
            'Оплата средн. в динамике, руб.': 'first',
            'Оплата средн. прогноз, руб.': 'first',
            'Клиент_дата_старта': 'first',
            'Клиент_дата_финиша': 'first',
            'Клиент_длительность': 'first',
            'Продление': 'first',
        }
        
        existing_agg = {k: v for k, v in agg_columns.items() if k in display_data.columns}
        
        # ВСЕГДА группируем
        region_data = display_data.groupby(group_cols).agg(existing_agg).reset_index()

        # ============================================
        # 4.5. ПОДМЕНА ДАТ НА УРОВНЕ КЛИЕНТА (только для выгрузки)
        # ============================================
        if group_cols == ['Регион']:
            if 'Клиент_дата_старта' in region_data.columns:
                region_data['Дата старта'] = region_data['Клиент_дата_старта']
                region_data['Дата финиша'] = region_data['Клиент_дата_финиша']
                region_data['Длительность'] = region_data['Клиент_длительность']
        
        # === ПЕРЕСЧЕТ ОПЛАТА ПЛАН СРЕДН. ПОСЛЕ АГРЕГАЦИИ ===
        if 'Оплата план' in region_data.columns and 'План проекта, шт.' in region_data.columns:
            mask_plan_positive = region_data['План проекта, шт.'] > 0
            region_data['Оплата план средн., руб.'] = 0.0
            if mask_plan_positive.any():
                region_data.loc[mask_plan_positive, 'Оплата план средн., руб.'] = (
                    region_data.loc[mask_plan_positive, 'Оплата план'] / 
                    region_data.loc[mask_plan_positive, 'План проекта, шт.']
                ).round(2)

        # === ПЕРЕСЧЕТ ОПЛАТА ФАКТ СРЕДН. ПОСЛЕ АГРЕГАЦИИ (ВСЕГДА) ===
        if 'Оплата факт' in region_data.columns and 'Факт проекта, шт.' in region_data.columns:
            mask_fact_positive = region_data['Факт проекта, шт.'] > 0
            region_data['Оплата факт средн., руб.'] = 0.0
            if mask_fact_positive.any():
                region_data.loc[mask_fact_positive, 'Оплата факт средн., руб.'] = (
                    region_data.loc[mask_fact_positive, 'Оплата факт'] / 
                    region_data.loc[mask_fact_positive, 'Факт проекта, шт.']
                ).round(2)
        
        # Определяем колонку прогноза
        forecast_col = None
        if 'Прогноз, шт' in region_data.columns:
            forecast_col = 'Прогноз, шт'
        elif 'Прогноз, шт.' in region_data.columns:
            forecast_col = 'Прогноз, шт.'
        
        # Метрика 1: Оплата план-факт средн., руб.
        if 'Оплата план средн., руб.' in region_data.columns and 'Оплата факт средн., руб.' in region_data.columns:
            region_data['Оплата план-факт средн., руб.'] = (
                region_data['Оплата план средн., руб.'] - region_data['Оплата факт средн., руб.']
            ).round(2)
        
        # Метрика 2: Оплата факт/план средн., %
        if 'Оплата план средн., руб.' in region_data.columns and 'Оплата факт средн., руб.' in region_data.columns:
            mask = region_data['Оплата план средн., руб.'] > 0
            region_data['Оплата факт/план средн., %'] = 0.0
            if mask.any():
                region_data.loc[mask, 'Оплата факт/план средн., %'] = (
                    region_data.loc[mask, 'Оплата факт средн., руб.'] / 
                    region_data.loc[mask, 'Оплата план средн., руб.'] * 100
                ).round(1)
        
        # Метрика 3: Оплата средн. в динамике, руб.
        if forecast_col and 'Оплата план средн., руб.' in region_data.columns and 'Оплата факт средн., руб.' in region_data.columns:
            region_data['Оплата средн. в динамике, руб.'] = (
                (region_data['Оплата план средн., руб.'] - region_data['Оплата факт средн., руб.']) * 
                region_data[forecast_col]
            ).round(2)
        
        # Метрика 4: Оплата средн. прогноз, руб.
        if 'Оплата план средн., руб.' in region_data.columns and 'Оплата факт средн., руб.' in region_data.columns and 'План проекта, шт.' in region_data.columns:
            region_data['Оплата средн. прогноз, руб.'] = (
                (region_data['Оплата план средн., руб.'] - region_data['Оплата факт средн., руб.']) * 
                region_data['План проекта, шт.']
            ).round(2)
        # ===================================================
        
        # ========== ДОБАВЛЕНИЕ КОЛОНОК ДЛЯ КРАТКОГО ОТЧЕТА ==========
        # 1. Прогноз, шт - используем существующий расчет из _calculate_metrics
        if 'Прогноз, шт' not in region_data.columns and 'Прогноз, шт.' in region_data.columns:
            region_data['Прогноз, шт'] = region_data['Прогноз, шт.']
        
        # 2. Прогноз ВП, % - рассчитываем если есть прогноз и план
        if 'Прогноз ВП, %' not in region_data.columns:
            if 'Прогноз, шт' in region_data.columns and 'План проекта, шт.' in region_data.columns:
                mask = region_data['План проекта, шт.'] > 0
                region_data['Прогноз ВП, %'] = 0.0
                region_data.loc[mask, 'Прогноз ВП, %'] = (
                    region_data.loc[mask, 'Прогноз, шт'] / 
                    region_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
        
        # 3. Отклонение на дату, шт. = Факт проекта, шт. - План на дату, шт.
        if 'Отклонение на дату, шт.' not in region_data.columns:
            if 'Факт проекта, шт.' in region_data.columns and 'План на дату, шт.' in region_data.columns:
                region_data['Отклонение на дату, шт.'] = (
                    region_data['Факт проекта, шт.'] - region_data['План на дату, шт.']
                ).round(1)

        # 4. Факт ВП, % - рассчитываем из фактических данных
        if 'Факт ВП, %' not in region_data.columns:
            if 'Факт проекта, шт.' in region_data.columns and 'План проекта, шт.' in region_data.columns:
                mask = region_data['План проекта, шт.'] > 0
                region_data['Факт ВП, %'] = 0.0
                region_data.loc[mask, 'Факт ВП, %'] = (
                    region_data.loc[mask, 'Факт проекта, шт.'] / 
                    region_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
        # ============================================================
        
        # Расчет средней оплаты
        if 'Оплата факт' in region_data.columns and 'Факт проекта, шт.' in region_data.columns:
            mask = region_data['Факт проекта, шт.'] > 0
            region_data['Оплата факт средн., руб.'] = 0.0
            region_data.loc[mask, 'Оплата факт средн., руб.'] = (
                region_data.loc[mask, 'Оплата факт'] / region_data.loc[mask, 'Факт проекта, шт.']
            ).round(2)
            region_data = region_data.drop('Оплата факт', axis=1)

        # Расчет средней оплаты для порученных
        if 'Оплата_поручено' in region_data.columns and 'Факт проекта_поручено, шт.' in region_data.columns:
            mask_assigned = region_data['Факт проекта_поручено, шт.'] > 0
            region_data['Оплата поручено средн., руб.'] = 0.0
            region_data.loc[mask_assigned, 'Оплата поручено средн., руб.'] = (
                region_data.loc[mask_assigned, 'Оплата_поручено'] / region_data.loc[mask_assigned, 'Факт проекта_поручено, шт.']
            ).round(2)
        
        # === СРЕДНИЙ ПЛАН НА ДЕНЬ ДЛЯ 100% ПЛАНА ===
        remaining_plan = region_data['План проекта, шт.'] - region_data['Факт проекта, шт.']
        remaining_plan = remaining_plan.clip(lower=0)
        days_left = region_data['Дней до конца проекта'].replace(0, 1)
        
        region_data['Ср. план на день для 100% плана'] = (
            np.ceil(remaining_plan / days_left)
        ).astype(int)
        
        # Преобразуем коды регионов в длинные названия
        if 'Регион' in region_data.columns:
            region_data['Регион'] = region_data['Регион'].apply(self._get_long_region)
    
        # Добавляем вычисляемые метрики
        mask_plan = region_data['План на дату, шт.'] > 0
        region_data['План/Факт на дату,%'] = 0.0
        if mask_plan.any():
            region_data.loc[mask_plan, 'План/Факт на дату,%'] = (
                region_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                region_data.loc[mask_plan, 'План на дату, шт.'] * 100
            ).round(1)
        
        mask_project_plan = region_data['План проекта, шт.'] > 0
        region_data['План/Факт проекта,%'] = 0.0
        if mask_project_plan.any():
            region_data.loc[mask_project_plan, 'План/Факт проекта,%'] = (
                region_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                region_data.loc[mask_project_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        region_data['△План/Факт на дату, шт'] = (
            region_data['Факт на дату, шт.'] - region_data['План на дату, шт.']
        ).round(1)
        
        region_data['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            region_data.loc[mask_plan, '△План/Факт на дату, %'] = (
                (region_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                 region_data.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100

        region_data['△План/Факт проекта, шт'] = (
            region_data['Факт проекта, шт.'] - region_data['План проекта, шт.']
        ).round(1)
        
        mask_project_plan = region_data['План проекта, шт.'] > 0
        region_data['△План/Факт проекта, %'] = 0.0
        if mask_project_plan.any():
            region_data.loc[mask_project_plan, '△План/Факт проекта, %'] = (
                (region_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                 region_data.loc[mask_project_plan, 'План проекта, шт.']) - 1
            ).round(3) * 100
        
        region_data['△План/Факт на дату, шт'] = (
            region_data['Факт на дату, шт.'] - region_data['План на дату, шт.']
        ).round(1)
        
        region_data['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            region_data.loc[mask_plan, '△План/Факт на дату, %'] = (
                (region_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                 region_data.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100

        region_data['△План/Факт проекта, шт'] = (
            region_data['Факт проекта, шт.'] - region_data['План проекта, шт.']
        ).round(1)
        
        mask_project_plan = region_data['План проекта, шт.'] > 0
        region_data['△План/Факт проекта, %'] = 0.0
        if mask_project_plan.any():
            region_data.loc[mask_project_plan, '△План/Факт проекта, %'] = (
                (region_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                 region_data.loc[mask_project_plan, 'План проекта, шт.']) - 1
            ).round(3) * 100
        
        
        # KPI
        st.markdown("### 📊 Ключевые показатели")
        
        col_kpi1, col_kpi2, col_kpi3, col_checkbox1, col_checkbox2, col_checkbox3 = st.columns([1, 1, 1, 0.35, 0.35, 0.45])
        with col_checkbox1:
            include_prodata = st.checkbox("📊 Продата", key="region_include_prodata")
        with col_checkbox2:
            include_prodlenie = st.checkbox("🔄 Продление", key="region_include_prodlenie")
        with col_checkbox3:
            extended_report = st.checkbox("📋 Расширенный отчет", key="region_extended_report")
        
        prodata_df = st.session_state.cleaned_data.get('prodata_processed', None)
        
        prodata_plan_total = 0
        prodata_fact_total = 0
        prodata_plan_date_total = 0
        prodata_fact_date_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'План проекта, шт.' in prodata_df.columns:
                prodata_plan_total = prodata_df['План проекта, шт.'].sum()
            if 'Факт проекта, шт.' in prodata_df.columns:
                prodata_fact_total = prodata_df['Факт проекта, шт.'].sum()
            if 'План на дату, шт.' in prodata_df.columns:
                prodata_plan_date_total = prodata_df['План на дату, шт.'].sum()
            if 'Факт на дату, шт.' in prodata_df.columns:
                prodata_fact_date_total = prodata_df['Факт на дату, шт.'].sum()
        
        # Рассчитываем общие значения
        plan_total = region_data['План проекта, шт.'].sum() if 'План проекта, шт.' in region_data.columns else 0
        fact_total = region_data['Факт проекта, шт.'].sum() if 'Факт проекта, шт.' in region_data.columns else 0
        plan_date_total = region_data['План на дату, шт.'].sum() if 'План на дату, шт.' in region_data.columns else 0
        fact_date_total = region_data['Факт на дату, шт.'].sum() if 'Факт на дату, шт.' in region_data.columns else 0
        assigned_total = region_data['Факт проекта_поручено, шт.'].sum() if 'Факт проекта_поручено, шт.' in region_data.columns else 0
        
        if include_prodata:
            plan_total += prodata_plan_total
            fact_total += prodata_fact_total
            plan_date_total += prodata_plan_date_total
            fact_date_total += prodata_fact_date_total
        
        # Отклонение на дату, шт. (Факт проекта - План на дату)
        deviation = fact_total - plan_date_total
        
        # Проценты
        pf_percent = (fact_total / plan_total * 100) if plan_total > 0 else 0
        
        # Расчет прогноза ВП по всем проектам
        if 'Прогноз, шт.' in region_data.columns:
            forecast_total = region_data['Прогноз, шт.'].sum()
        else:
            forecast_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'Прогноз, шт.' in prodata_df.columns:
                forecast_total += prodata_df['Прогноз, шт.'].sum()
        
        forecast_percent = (forecast_total / plan_total * 100) if plan_total > 0 else 0
        
        # РЯД 1: План проекта, Факт проекта, Факт ВП, %
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("📊 План проекта", f"{plan_total:,.0f} шт")
        with col2:
            st.metric("✅ Факт проекта", f"{fact_total:,.0f} шт")
        with col3:
            st.metric("🎯 Факт ВП, %", f"{pf_percent:.1f}%")
        
        # РЯД 2: Отклонение, Факт поручено, Прогноз ВП, %
        col4, col5, col6 = st.columns(3)
        with col4:
            st.metric("📉 Отклонение на дату, шт.", f"{deviation:+,.0f}")
        with col5:
            st.metric("📋 Факт поручено, шт", f"{assigned_total:,.0f}")
        with col6:
            st.metric("🔮 Прогноз ВП, %", f"{forecast_percent:.1f}%")
        
        # Отображаем таблицу
        display_cols = ['Регион']
        
        if show_client and 'Клиент' in region_data.columns:
            display_cols.append('Клиент')
        if show_project and 'Проект' in region_data.columns:
            display_cols.append('Проект')
        if show_wave and 'Волна' in region_data.columns:
            display_cols.append('Волна')
        if show_dsm and 'DSM' in region_data.columns:
            display_cols.append('DSM')
        if show_asm and 'ASM' in region_data.columns:
            display_cols.append('ASM')
        if show_rs and 'RS' in region_data.columns:
            display_cols.append('RS')
        if show_po and 'ПО' in region_data.columns:
            display_cols.append('ПО')
        
        # Колонки, которые показываются всегда
        always_show = [
            'План проекта, шт.', 
            'Факт проекта, шт.',
            'План на дату, шт.',
            'Факт на дату, шт.',
            'План/Факт проекта,%',
            '△План/Факт проекта, шт',
            '△План/Факт проекта, %',
            'План/Факт на дату,%',
            '△План/Факт на дату, шт',
            '△План/Факт на дату, %',
            'Фокус',
            'Прогноз на месяц, шт.',
            'Длительность',
            'Дней до конца проекта',
            'Утилизация тайминга, %',
            'Ср. план на день для 100% плана',
            'Метод подбора дат',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.' 
        ]
        
        # Колонки-группы: только то, что выбрано чек-боксами «Детализация»
        group_cols_ordered = [c for c in display_cols if c in region_data.columns]

        # Преобразуем коды регионов в названия
        if 'Регион' in region_data.columns:
            region_data['Регион'] = region_data['Регион'].apply(self._get_long_region)

        # Краткий отчёт: 8 метрик
        brief_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата финиша',
            'Факт ВП, %',
            'Отклонение на дату, шт.',
            'Прогноз ВП, %',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
        ]

        # Расширенный отчёт: 22 метрики
        extended_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата старта',
            'Дата финиша',
            'Длительность',
            'Дней до конца проекта',
            'План на дату, шт.',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            '△План/Факт проекта, шт',
            'Факт ВП, %',
            'Прогноз ВП, %',
            'Прогноз, шт.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата поручено средн., руб.',
            'Кол-во RS',
            'Кол-во анкет на 1 RS, шт.',
            'Кол-во ТП',
            'Кол-во анкет на 1 ТП, шт.',
        ]

        # Заглушки (пишутся в region_data → попадут в Excel)
        if 'Кол-во RS' not in region_data.columns:
            region_data['Кол-во RS'] = ''
        if 'Кол-во анкет на 1 RS, шт.' not in region_data.columns:
            region_data['Кол-во анкет на 1 RS, шт.'] = ''
        if 'Кол-во ТП' not in region_data.columns:
            region_data['Кол-во ТП'] = '—'
        if 'Кол-во анкет на 1 ТП, шт.' not in region_data.columns:
            region_data['Кол-во анкет на 1 ТП, шт.'] = '—'

        metric_cols = extended_metrics if extended_report else brief_metrics

        final_cols = group_cols_ordered + [
            c for c in metric_cols
            if c in region_data.columns and c not in group_cols_ordered
        ]

        st.dataframe(
            region_data[final_cols],
            use_container_width=True,
            hide_index=True,
            column_config={
                'Дата старта': st.column_config.DateColumn('Дата старта', format='YYYY-MM-DD'),
                'Дата финиша': st.column_config.DateColumn('Дата финиша', format='YYYY-MM-DD'),
            }
        )
        
        # Удаляем лишние колонки перед выгрузкой
        cols_to_drop = ['Оплата_поручено']
        for col in cols_to_drop:
            if col in region_data.columns:
                region_data = region_data.drop(col, axis=1)
        
        # Кнопка скачивания
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            region_data.to_excel(writer, sheet_name='Регионы', index=False)
        
        st.download_button(
            label="⬇️ Скачать Excel",
            data=output.getvalue(),
            file_name=f"регионы_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )

        # Кнопка скачивания краткого отчета
        brief_cols = [
            'Клиент',
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Факт ВП, %',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Длительность',
            'Дата старта',
            'Дата финиша',
            'Дней до конца проекта',
            'Прогноз, шт',
            'Прогноз ВП, %',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.'
        ]
        
        # Оставляем только существующие колонки
        existing_brief_cols = [col for col in brief_cols if col in region_data.columns]
        brief_report = region_data[existing_brief_cols].copy()
        
        output_brief = BytesIO()
        with pd.ExcelWriter(output_brief, engine='openpyxl') as writer:
            brief_report.to_excel(writer, sheet_name='Краткий_отчет', index=False)
        
        st.download_button(
            label="📊 Скачать краткий отчет",
            data=output_brief.getvalue(),
            file_name=f"краткий_отчет_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary",
            use_container_width=True,
            key="download_brief_region"
        )
    
    def create_dsm_tab(self, data, hierarchy_df=None):
        """Создает вкладку DSM с фильтрами в форме"""
        if data is None or data.empty:
            st.warning("⚠️ Нет данных для отчета")
            return
        
        st.subheader("📊 Сводка по DSM")
        
        # Переименовываем колонки
        rename_cols = {'ЗОД': 'DSM', 'АСС': 'ASM', 'ЭМ': 'RS'}
        data = data.rename(columns=rename_cols)
        
        region_col = 'Регион'
        if 'Регион short' in data.columns and 'Регион' not in data.columns:
            region_col = 'Регион short'
        
        # ============================================
        # 1. БАЗОВЫЕ АГРЕГАЦИИ (один раз за сессию)
        # ============================================
        
        data_hash = hash(data.values.tobytes()) if not data.empty else 0
        
        if 'dsm_base_data' not in st.session_state or st.session_state.get('dsm_data_hash') != data_hash:
            base_agg = self._compute_base_dsm_aggregations(data, region_col)
            st.session_state.dsm_base_data = base_agg
            st.session_state.dsm_data_hash = data_hash
            st.session_state.dsm_filtered_data = None
        
        base_data = st.session_state.dsm_base_data
        all_dsm = base_data['all_dsm']
        
        # ============================================
        # 2. ФИЛЬТРЫ В ФОРМЕ
        # ============================================
        
        with st.form("dsm_filters_form"):
            
            all_asm = base_data['all_asm']
            all_clients = base_data['all_clients']
            all_projects = base_data['all_projects']
            all_waves = base_data['all_waves']
            all_regions_display = base_data['regions_display']
            region_map = base_data['region_map']
            
            st.markdown("### 🔍 Фильтры")
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                st.markdown("**DSM**")
                dsm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="dsm_dsm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('dsm_dsm_mode', 'Включить') == 'Включить' else 1
                )
                dsm_mode = st.session_state.dsm_dsm_mode
                
                dsm_selected = st.multiselect(
                    "Выбрать DSM",
                    all_dsm,
                    key="dsm_dsm_values",
                    default=[]
                )
            
            with col2:
                st.markdown("**ASM**")
                asm_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="dsm_asm_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('dsm_asm_mode', 'Включить') == 'Включить' else 1
                )
                asm_mode = st.session_state.dsm_asm_mode

                asm_options = all_asm
                asm_selected = st.multiselect(
                    "Выбрать ASM",
                    asm_options,
                    key="dsm_asm_values",
                    default=[]
                )
            
            with col3:
                st.markdown("**Клиент**")
                client_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="dsm_client_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('dsm_client_mode', 'Включить') == 'Включить' else 1
                )
                client_mode = st.session_state.dsm_client_mode
                
                client_filtered = all_clients
                if dsm_selected:
                    client_filtered = [c for c in client_filtered if c in dsm_selected]
                
                client_selected = st.multiselect(
                    "Выбрать клиента",
                    client_filtered,
                    key="dsm_client_values",
                    default=[]
                )
            
            with col4:
                st.markdown("**Регион**")
                region_mode = st.radio(
                    "Режим",
                    ["Включить", "Исключить"],
                    key="dsm_region_mode",
                    horizontal=True,
                    index=0 if st.session_state.get('dsm_region_mode', 'Включить') == 'Включить' else 1
                )
                region_mode = st.session_state.dsm_region_mode
                
                region_selected_display = st.multiselect(
                    "Выбрать регион",
                    all_regions_display,
                    key="dsm_region_values",
                    default=[]
                )
                region_selected = [region_map.get(name, name) for name in region_selected_display]
                
                region_mode = st.session_state.dsm_region_mode
            
            st.markdown("---")
            
            apply_filters = st.form_submit_button(
                "✅ Применить фильтры",
                type="primary",
                use_container_width=True,
                key="dsm_apply_filters_btn"
            )
        
        # ============================================
        # 3. ПРИМЕНЯЕМ ФИЛЬТРЫ
        # ============================================
        
        if apply_filters:
            filtered_data = self._apply_dsm_filters(
                base_data['raw_data'],
                dsm_selected, st.session_state.dsm_dsm_mode,
                asm_selected, st.session_state.dsm_asm_mode,
                client_selected, st.session_state.dsm_client_mode,
                region_selected, st.session_state.dsm_region_mode,
                region_col
            )
            st.session_state.dsm_filtered_data = filtered_data
        
        if st.session_state.dsm_filtered_data is not None:
            display_data = st.session_state.dsm_filtered_data
        else:
            display_data = base_data['raw_data']

        # ============================================
        # ФИЛЬТР ПО КОЛОНКЕ "ПРОДЛЕНИЕ"
        # ============================================
        if st.session_state.get('dsm_include_prodlenie', False):
            if 'Продление' in display_data.columns:
                display_data = display_data[display_data['Продление'] == 1]
            else:
                st.warning("⚠️ Колонка 'Продление' не найдена в данных")
        # ============================================
        
        # ============================================
        # 4. РАЗВЕРТКА И ОТОБРАЖЕНИЕ
        # ============================================
        
        st.subheader("📊 Детализация")
        
        col1, col2, col3, col4, col5, col6, col7 = st.columns(7)
        with col1:
            show_client = st.checkbox("Клиент", key='dsm_show_client')
        with col2:
            show_project = st.checkbox("Код проекта", key='dsm_show_project')
        with col3:
            show_wave = st.checkbox("Волна", key='dsm_show_wave')
        with col4:
            show_region = st.checkbox("Регионы", key='dsm_show_region')
        with col5:
            show_asm = st.checkbox("ASM", key='dsm_show_asm')
        with col6:
            show_rs = st.checkbox("RS", key='dsm_show_rs')
        with col7:
            show_po = st.checkbox("ПО", key='dsm_show_po')
        
        # Формируем groupby в зависимости от чек-боксов
        group_cols = ['DSM']
        
        if show_client and 'Клиент' in display_data.columns:
            group_cols.append('Клиент')
        if show_project and 'Проект' in display_data.columns:
            group_cols.append('Проект')
        if show_wave and 'Волна' in display_data.columns:
            group_cols.append('Волна')
        if show_region and region_col in display_data.columns:
            group_cols.append(region_col)
        if show_asm and 'ASM' in display_data.columns:
            group_cols.append('ASM')
        if show_rs and 'RS' in display_data.columns:
            group_cols.append('RS')
        if show_po and 'ПО' in display_data.columns:
            group_cols.append('ПО')
        
        display_data = self.calculate_focus(display_data, aggregation_level='wave')
        
        # Агрегируем для отображения
        agg_columns = {
            'План проекта, шт.': 'sum',
            'План на дату, шт.': 'sum',
            'Факт проекта, шт.': 'sum',
            'Факт на дату, шт.': 'sum',
            'Длительность': 'first',
            'Дата старта': 'first',
            'Дата финиша': 'first',
            'Дата старта_гугл': 'first',
            'Дата финиша_гугл': 'first',
            'Коэффициент месяца': 'first',
            'Метод подбора дат': 'first',
            'Дней до конца проекта': 'first',
            'Прогноз, шт.': 'sum',
            'Утилизация тайминга, %': 'first',
            'Ср. план на день для 100% плана': 'sum',
            'Фокус': 'first',
            'Оплата план': 'sum',
            'plan_payment_per_visit': 'first',
            'Оплата факт': 'sum',
            'Оплата_поручено': 'sum',
            'Факт проекта_поручено, шт.': 'sum',
            'Факт проекта_не_поручено, шт.': 'sum',
            'Оплата план средн., руб.': 'first',
            'Оплата факт средн., руб.': 'first',
            'Оплата план-факт средн., руб.': 'first',
            'Оплата факт/план средн., %': 'first',
            'Оплата средн. в динамике, руб.': 'first',
            'Оплата средн. прогноз, руб.': 'first',
            'Клиент_дата_старта': 'first',
            'Клиент_дата_финиша': 'first',
            'Клиент_длительность': 'first',
            'Продление': 'first',
        }
        
        existing_agg = {k: v for k, v in agg_columns.items() if k in display_data.columns}

        # ВСЕГДА группируем
        dsm_data = display_data.groupby(group_cols).agg(existing_agg).reset_index()

        # ============================================
        # 4.5. ПОДМЕНА ДАТ НА УРОВНЕ КЛИЕНТА (только для выгрузки)
        # ============================================
        if group_cols == ['DSM']:
            if 'Клиент_дата_старта' in dsm_data.columns:
                dsm_data['Дата старта'] = dsm_data['Клиент_дата_старта']
                dsm_data['Дата финиша'] = dsm_data['Клиент_дата_финиша']
                dsm_data['Длительность'] = dsm_data['Клиент_длительность']
        
        # === ПЕРЕСЧЕТ ОПЛАТА ПЛАН СРЕДН. ПОСЛЕ АГРЕГАЦИИ ===
        if 'Оплата план' in dsm_data.columns and 'План проекта, шт.' in dsm_data.columns:
            mask_plan_positive = dsm_data['План проекта, шт.'] > 0
            dsm_data['Оплата план средн., руб.'] = 0.0
            if mask_plan_positive.any():
                dsm_data.loc[mask_plan_positive, 'Оплата план средн., руб.'] = (
                    dsm_data.loc[mask_plan_positive, 'Оплата план'] / 
                    dsm_data.loc[mask_plan_positive, 'План проекта, шт.']
                ).round(2)

        # === ПЕРЕСЧЕТ ОПЛАТА ФАКТ СРЕДН. ПОСЛЕ АГРЕГАЦИИ (ВСЕГДА) ===
        if 'Оплата факт' in dsm_data.columns and 'Факт проекта, шт.' in dsm_data.columns:
            mask_fact_positive = dsm_data['Факт проекта, шт.'] > 0
            dsm_data['Оплата факт средн., руб.'] = 0.0
            if mask_fact_positive.any():
                dsm_data.loc[mask_fact_positive, 'Оплата факт средн., руб.'] = (
                    dsm_data.loc[mask_fact_positive, 'Оплата факт'] / 
                    dsm_data.loc[mask_fact_positive, 'Факт проекта, шт.']
                ).round(2)
        
        # Определяем колонку прогноза
        forecast_col = None
        if 'Прогноз, шт' in dsm_data.columns:
            forecast_col = 'Прогноз, шт'
        elif 'Прогноз, шт.' in dsm_data.columns:
            forecast_col = 'Прогноз, шт.'
        
        # Метрика 1: Оплата план-факт средн., руб.
        if 'Оплата план средн., руб.' in dsm_data.columns and 'Оплата факт средн., руб.' in dsm_data.columns:
            dsm_data['Оплата план-факт средн., руб.'] = (
                dsm_data['Оплата план средн., руб.'] - dsm_data['Оплата факт средн., руб.']
            ).round(2)
        
        # Метрика 2: Оплата факт/план средн., %
        if 'Оплата план средн., руб.' in dsm_data.columns and 'Оплата факт средн., руб.' in dsm_data.columns:
            mask = dsm_data['Оплата план средн., руб.'] > 0
            dsm_data['Оплата факт/план средн., %'] = 0.0
            if mask.any():
                dsm_data.loc[mask, 'Оплата факт/план средн., %'] = (
                    dsm_data.loc[mask, 'Оплата факт средн., руб.'] / 
                    dsm_data.loc[mask, 'Оплата план средн., руб.'] * 100
                ).round(1)
        
        # Метрика 3: Оплата средн. в динамике, руб.
        if forecast_col and 'Оплата план средн., руб.' in dsm_data.columns and 'Оплата факт средн., руб.' in dsm_data.columns:
            dsm_data['Оплата средн. в динамике, руб.'] = (
                (dsm_data['Оплата план средн., руб.'] - dsm_data['Оплата факт средн., руб.']) * 
                dsm_data[forecast_col]
            ).round(2)
        
        # Метрика 4: Оплата средн. прогноз, руб.
        if 'Оплата план средн., руб.' in dsm_data.columns and 'Оплата факт средн., руб.' in dsm_data.columns and 'План проекта, шт.' in dsm_data.columns:
            dsm_data['Оплата средн. прогноз, руб.'] = (
                (dsm_data['Оплата план средн., руб.'] - dsm_data['Оплата факт средн., руб.']) * 
                dsm_data['План проекта, шт.']
            ).round(2)
        
        # ========== ДОБАВЛЕНИЕ КОЛОНОК ДЛЯ КРАТКОГО ОТЧЕТА ==========
        # 1. Прогноз, шт - используем существующий расчет из _calculate_metrics
        if 'Прогноз, шт' not in dsm_data.columns and 'Прогноз, шт.' in dsm_data.columns:
            dsm_data['Прогноз, шт'] = dsm_data['Прогноз, шт.']
        
        # 2. Прогноз ВП, % - рассчитываем если есть прогноз и план
        if 'Прогноз ВП, %' not in dsm_data.columns:
            if 'Прогноз, шт' in dsm_data.columns and 'План проекта, шт.' in dsm_data.columns:
                mask = dsm_data['План проекта, шт.'] > 0
                dsm_data['Прогноз ВП, %'] = 0.0
                dsm_data.loc[mask, 'Прогноз ВП, %'] = (
                    dsm_data.loc[mask, 'Прогноз, шт'] / 
                    dsm_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
        
        # 3. Отклонение на дату, шт. = Факт проекта, шт. - План на дату, шт.
        if 'Отклонение на дату, шт.' not in dsm_data.columns:
            if 'Факт проекта, шт.' in dsm_data.columns and 'План на дату, шт.' in dsm_data.columns:
                dsm_data['Отклонение на дату, шт.'] = (
                    dsm_data['Факт проекта, шт.'] - dsm_data['План на дату, шт.']
                ).round(1)

        # 4. Факт ВП, % - рассчитываем из фактических данных
        if 'Факт ВП, %' not in dsm_data.columns:
            if 'Факт проекта, шт.' in dsm_data.columns and 'План проекта, шт.' in dsm_data.columns:
                mask = dsm_data['План проекта, шт.'] > 0
                dsm_data['Факт ВП, %'] = 0.0
                dsm_data.loc[mask, 'Факт ВП, %'] = (
                    dsm_data.loc[mask, 'Факт проекта, шт.'] / 
                    dsm_data.loc[mask, 'План проекта, шт.'] * 100
                ).round(1)
        # ============================================================
        
        # Расчет средней оплаты
        if 'Оплата факт' in dsm_data.columns and 'Факт проекта, шт.' in dsm_data.columns:
            mask = dsm_data['Факт проекта, шт.'] > 0
            dsm_data['Оплата факт средн., руб.'] = 0.0
            dsm_data.loc[mask, 'Оплата факт средн., руб.'] = (
                dsm_data.loc[mask, 'Оплата факт'] / dsm_data.loc[mask, 'Факт проекта, шт.']
            ).round(2)
            dsm_data = dsm_data.drop('Оплата факт', axis=1)

        # Расчет средней оплаты для порученных
        if 'Оплата_поручено' in dsm_data.columns and 'Факт проекта_поручено, шт.' in dsm_data.columns:
            mask_assigned = dsm_data['Факт проекта_поручено, шт.'] > 0
            dsm_data['Оплата поручено средн., руб.'] = 0.0
            dsm_data.loc[mask_assigned, 'Оплата поручено средн., руб.'] = (
                dsm_data.loc[mask_assigned, 'Оплата_поручено'] / dsm_data.loc[mask_assigned, 'Факт проекта_поручено, шт.']
            ).round(2)
        
        # === СРЕДНИЙ ПЛАН НА ДЕНЬ ДЛЯ 100% ПЛАНА ===
        remaining_plan = dsm_data['План проекта, шт.'] - dsm_data['Факт проекта, шт.']
        remaining_plan = remaining_plan.clip(lower=0)
        days_left = dsm_data['Дней до конца проекта'].replace(0, 1)
        
        dsm_data['Ср. план на день для 100% плана'] = (
            np.ceil(remaining_plan / days_left)
        ).astype(int)

        # Добавляем вычисляемые метрики
        mask_plan = dsm_data['План на дату, шт.'] > 0

        # Преобразуем коды регионов в длинные названия
        if 'Регион' in dsm_data.columns:
            dsm_data['Регион'] = dsm_data['Регион'].apply(self._get_long_region)
        
        # Добавляем вычисляемые метрики
        mask_plan = dsm_data['План на дату, шт.'] > 0
        dsm_data['План/Факт на дату,%'] = 0.0
        if mask_plan.any():
            dsm_data.loc[mask_plan, 'План/Факт на дату,%'] = (
                dsm_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                dsm_data.loc[mask_plan, 'План на дату, шт.'] * 100
            ).round(1)
        
        mask_project_plan = dsm_data['План проекта, шт.'] > 0
        dsm_data['План/Факт проекта,%'] = 0.0
        if mask_project_plan.any():
            dsm_data.loc[mask_project_plan, 'План/Факт проекта,%'] = (
                dsm_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                dsm_data.loc[mask_project_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        dsm_data['△План/Факт на дату, шт'] = (
            dsm_data['Факт на дату, шт.'] - dsm_data['План на дату, шт.']
        ).round(1)
        
        dsm_data['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            dsm_data.loc[mask_plan, '△План/Факт на дату, %'] = (
                (dsm_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                 dsm_data.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100

        dsm_data['△План/Факт проекта, шт'] = (
            dsm_data['Факт проекта, шт.'] - dsm_data['План проекта, шт.']
        ).round(1)
        
        mask_project_plan = dsm_data['План проекта, шт.'] > 0
        dsm_data['△План/Факт проекта, %'] = 0.0
        if mask_project_plan.any():
            dsm_data.loc[mask_project_plan, '△План/Факт проекта, %'] = (
                (dsm_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                 dsm_data.loc[mask_project_plan, 'План проекта, шт.']) - 1
            ).round(3) * 100
        
        dsm_data['△План/Факт на дату, шт'] = (
            dsm_data['Факт на дату, шт.'] - dsm_data['План на дату, шт.']
        ).round(1)
        
        dsm_data['△План/Факт на дату, %'] = 0.0
        if mask_plan.any():
            dsm_data.loc[mask_plan, '△План/Факт на дату, %'] = (
                (dsm_data.loc[mask_plan, 'Факт на дату, шт.'] / 
                 dsm_data.loc[mask_plan, 'План на дату, шт.']) - 1
            ).round(3) * 100

        dsm_data['△План/Факт проекта, шт'] = (
            dsm_data['Факт проекта, шт.'] - dsm_data['План проекта, шт.']
        ).round(1)
        
        mask_project_plan = dsm_data['План проекта, шт.'] > 0
        dsm_data['△План/Факт проекта, %'] = 0.0
        if mask_project_plan.any():
            dsm_data.loc[mask_project_plan, '△План/Факт проекта, %'] = (
                (dsm_data.loc[mask_project_plan, 'Факт проекта, шт.'] / 
                 dsm_data.loc[mask_project_plan, 'План проекта, шт.']) - 1
            ).round(3) * 100
        
        
        # KPI
        st.markdown("### 📊 Ключевые показатели")
        
        col_kpi1, col_kpi2, col_kpi3, col_checkbox1, col_checkbox2, col_checkbox3 = st.columns([1, 1, 1, 0.35, 0.35, 0.45])
        with col_checkbox1:
            include_prodata = st.checkbox("📊 Продата", key="dsm_include_prodata")
        with col_checkbox2:
            include_prodlenie = st.checkbox("🔄 Продление", key="dsm_include_prodlenie")
        with col_checkbox3:
            extended_report = st.checkbox("📋 Расширенный отчет", key="dsm_extended_report")
        
        prodata_df = st.session_state.cleaned_data.get('prodata_processed', None)
        
        prodata_plan_total = 0
        prodata_fact_total = 0
        prodata_plan_date_total = 0
        prodata_fact_date_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'План проекта, шт.' in prodata_df.columns:
                prodata_plan_total = prodata_df['План проекта, шт.'].sum()
            if 'Факт проекта, шт.' in prodata_df.columns:
                prodata_fact_total = prodata_df['Факт проекта, шт.'].sum()
            if 'План на дату, шт.' in prodata_df.columns:
                prodata_plan_date_total = prodata_df['План на дату, шт.'].sum()
            if 'Факт на дату, шт.' in prodata_df.columns:
                prodata_fact_date_total = prodata_df['Факт на дату, шт.'].sum()
        
        # Рассчитываем общие значения
        plan_total = dsm_data['План проекта, шт.'].sum() if 'План проекта, шт.' in dsm_data.columns else 0
        fact_total = dsm_data['Факт проекта, шт.'].sum() if 'Факт проекта, шт.' in dsm_data.columns else 0
        plan_date_total = dsm_data['План на дату, шт.'].sum() if 'План на дату, шт.' in dsm_data.columns else 0
        fact_date_total = dsm_data['Факт на дату, шт.'].sum() if 'Факт на дату, шт.' in dsm_data.columns else 0
        assigned_total = dsm_data['Факт проекта_поручено, шт.'].sum() if 'Факт проекта_поручено, шт.' in dsm_data.columns else 0
        
        if include_prodata:
            plan_total += prodata_plan_total
            fact_total += prodata_fact_total
            plan_date_total += prodata_plan_date_total
            fact_date_total += prodata_fact_date_total
        
        # Отклонение на дату, шт. (Факт проекта - План на дату)
        deviation = fact_total - plan_date_total
        
        # Проценты
        pf_percent = (fact_total / plan_total * 100) if plan_total > 0 else 0
        # Расчет прогноза ВП по всем проектам
        if 'Прогноз, шт.' in dsm_data.columns:
            forecast_total = dsm_data['Прогноз, шт.'].sum()
        else:
            forecast_total = 0
        
        if include_prodata and prodata_df is not None and not prodata_df.empty:
            if 'Прогноз, шт.' in prodata_df.columns:
                forecast_total += prodata_df['Прогноз, шт.'].sum()
        
        forecast_percent = (forecast_total / plan_total * 100) if plan_total > 0 else 0
        
        # РЯД 1: План проекта, Факт проекта, Факт ВП, %
        col1, col2, col3 = st.columns(3)
        with col1:
            st.metric("📊 План проекта", f"{plan_total:,.0f} шт")
        with col2:
            st.metric("✅ Факт проекта", f"{fact_total:,.0f} шт")
        with col3:
            st.metric("🎯 Факт ВП, %", f"{pf_percent:.1f}%")
        
        # РЯД 2: Отклонение, Факт поручено, Прогноз ВП, %
        col4, col5, col6 = st.columns(3)
        with col4:
            st.metric("📉 Отклонение на дату, шт.", f"{deviation:+,.0f}")
        with col5:
            st.metric("📋 Факт поручено, шт", f"{assigned_total:,.0f}")
        with col6:
            st.metric("🔮 Прогноз ВП, %", f"{forecast_percent:.1f}%")
        
        # Отображаем таблицу
        display_cols = ['DSM']
        
        if show_client and 'Клиент' in dsm_data.columns:
            display_cols.append('Клиент')
        if show_project and 'Проект' in dsm_data.columns:
            display_cols.append('Проект')
        if show_wave and 'Волна' in dsm_data.columns:
            display_cols.append('Волна')
        if show_region and region_col in dsm_data.columns:
            display_cols.append(region_col)
        if show_asm and 'ASM' in dsm_data.columns:
            display_cols.append('ASM')
        if show_rs and 'RS' in dsm_data.columns:
            display_cols.append('RS')
        if show_po and 'ПО' in dsm_data.columns:
            display_cols.append('ПО')
        
        # Колонки, которые показываются всегда
        always_show = [
            'План проекта, шт.', 
            'Факт проекта, шт.',
            'План на дату, шт.',
            'Факт на дату, шт.',
            'План/Факт проекта,%',
            '△План/Факт проекта, шт',
            '△План/Факт проекта, %',
            'План/Факт на дату,%',
            '△План/Факт на дату, шт',
            '△План/Факт на дату, %',
            'Фокус',
            'Прогноз на месяц, шт.',
            'Длительность',
            'Дней до конца проекта',
            'Утилизация тайминга, %',
            'Ср. план на день для 100% плана',
            'Метод подбора дат',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.' 
        ]
        
        # Колонки-группы: только то, что выбрано чек-боксами «Детализация»
        group_cols_ordered = [c for c in display_cols if c in dsm_data.columns]

        # Краткий отчёт: 8 метрик
        brief_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата финиша',
            'Факт ВП, %',
            'Отклонение на дату, шт.',
            'Прогноз ВП, %',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
        ]

        # Расширенный отчёт: 22 метрики
        extended_metrics = [
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Дата старта',
            'Дата финиша',
            'Длительность',
            'Дней до конца проекта',
            'План на дату, шт.',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            '△План/Факт проекта, шт',
            'Факт ВП, %',
            'Прогноз ВП, %',
            'Прогноз, шт.',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата поручено средн., руб.',
            'Кол-во RS',
            'Кол-во анкет на 1 RS, шт.',
            'Кол-во ТП',
            'Кол-во анкет на 1 ТП, шт.',
        ]

        # Заглушки (пишутся в dsm_data → попадут в Excel)
        if 'Кол-во RS' not in dsm_data.columns:
            dsm_data['Кол-во RS'] = ''
        if 'Кол-во анкет на 1 RS, шт.' not in dsm_data.columns:
            dsm_data['Кол-во анкет на 1 RS, шт.'] = ''
        if 'Кол-во ТП' not in dsm_data.columns:
            dsm_data['Кол-во ТП'] = '—'
        if 'Кол-во анкет на 1 ТП, шт.' not in dsm_data.columns:
            dsm_data['Кол-во анкет на 1 ТП, шт.'] = '—'

        metric_cols = extended_metrics if extended_report else brief_metrics

        final_cols = group_cols_ordered + [
            c for c in metric_cols
            if c in dsm_data.columns and c not in group_cols_ordered
        ]

        st.dataframe(
            dsm_data[final_cols],
            use_container_width=True,
            hide_index=True,
            column_config={
                'Дата старта': st.column_config.DateColumn('Дата старта', format='YYYY-MM-DD'),
                'Дата финиша': st.column_config.DateColumn('Дата финиша', format='YYYY-MM-DD'),
            }
        )

        # Удаляем лишние колонки перед выгрузкой
        cols_to_drop = ['Оплата_поручено']
        for col in cols_to_drop:
            if col in dsm_data.columns:
                dsm_data = dsm_data.drop(col, axis=1)
        
        # Кнопка скачивания
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            dsm_data.to_excel(writer, sheet_name='DSM', index=False)
        
        st.download_button(
            label="⬇️ Скачать Excel",
            data=output.getvalue(),
            file_name=f"dsm_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )

        # Кнопка скачивания краткого отчета
        brief_cols = [
            'Клиент',
            'План проекта, шт.',
            'Факт проекта, шт.',
            'Факт ВП, %',
            'Факт проекта_поручено, шт.',
            'Факт проекта_не_поручено, шт.',
            'Длительность',
            'Дата старта',
            'Дата финиша',
            'Дней до конца проекта',
            'Прогноз, шт',
            'Прогноз ВП, %',
            'Отклонение на дату, шт.',
            'Ср. план на день для 100% плана',
            'Оплата план',
            'Оплата план средн., руб.',
            'Оплата факт средн., руб.',
            'Оплата план-факт средн., руб.',
            'Оплата факт/план средн., %',
            'Оплата средн. в динамике, руб.',
            'Оплата средн. прогноз, руб.',
            'Оплата поручено средн., руб.'
        ]
        
        # Оставляем только существующие колонки
        existing_brief_cols = [col for col in brief_cols if col in dsm_data.columns]
        brief_report = dsm_data[existing_brief_cols].copy()
        
        output_brief = BytesIO()
        with pd.ExcelWriter(output_brief, engine='openpyxl') as writer:
            brief_report.to_excel(writer, sheet_name='Краткий_отчет', index=False)
        
        st.download_button(
            label="📊 Скачать краткий отчет",
            data=output_brief.getvalue(),
            file_name=f"краткий_отчет_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary",
            use_container_width=True,
            key="download_brief_dsm"
        )
    def create_prodata_table(self, prodata_df):
        """
        Создает отдельную таблицу для ПроДата с возможностью развертки по Типу мониторинга
        Формат: Клиент | Тип мониторинга | Факт проекта
        """
        if prodata_df is None or prodata_df.empty:
            return
        
        st.markdown("---")
        st.subheader("📊 ПроДата (Мониторинги)")
        st.caption("Данные ПроДата не участвуют в основной таблице проектов")
        
        # Чек-бокс для развертки (по умолчанию выключен)
        show_detail = st.checkbox("📋 Показать детализацию по типам мониторинга", key="prodata_detail", value=False)
        
        if show_detail:
            # Развернутая таблица - показываем каждый тип мониторинга отдельно
            table_df = prodata_df[['Клиент', 'Тип мониторинга', 'Факт проекта, шт.']].copy()
            table_df = table_df.sort_values(['Клиент', 'Тип мониторинга'])
            
            # Форматирование
            table_df['Факт проекта, шт.'] = table_df['Факт проекта, шт.'].map(lambda x: f"{x:.1f}")
            
            # Отображаем таблицу
            st.dataframe(
                table_df,
                use_container_width=True,
                hide_index=True,
                column_config={
                    'Клиент': 'Клиент',
                    'Тип мониторинга': 'Тип мониторинга',
                    'Факт проекта, шт.': st.column_config.TextColumn('Факт проекта, шт.')
                }
            )
            
            # Кнопка скачивания для развернутой таблицы
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                table_df.to_excel(writer, sheet_name='ПроДата_детально', index=False)
            
            st.download_button(
                label="⬇️ Скачать ПроДата (детально)",
                data=output.getvalue(),
                file_name=f"prodata_detailed_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="secondary",
                use_container_width=True
            )
        else:
            # Свернутая таблица - группируем по клиенту (суммируем все типы мониторинга)
            prodata_agg = prodata_df.groupby('Клиент')['Факт проекта, шт.'].sum().reset_index()
            prodata_agg = prodata_agg.sort_values('Клиент')
            
            # Форматирование
            prodata_agg['Факт проекта, шт.'] = prodata_agg['Факт проекта, шт.'].map(lambda x: f"{x:.1f}")
            
            # Отображаем таблицу
            st.dataframe(
                prodata_agg,
                use_container_width=True,
                hide_index=True,
                column_config={
                    'Клиент': 'Клиент',
                    'Факт проекта, шт.': st.column_config.TextColumn('Факт проекта, шт.')
                }
            )
            
            # Кнопка скачивания для свернутой таблицы
            output = BytesIO()
            with pd.ExcelWriter(output, engine='openpyxl') as writer:
                prodata_agg.to_excel(writer, sheet_name='ПроДата', index=False)
            
            st.download_button(
                label="⬇️ Скачать ПроДата",
                data=output.getvalue(),
                file_name=f"prodata_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="secondary",
                use_container_width=True
            )
    def create_dynamics_tab(self, data, visits_df, calc_params):
        """
        Создает вкладку Динамика с фактом визитов по дням
        АСМ — основные строки, Клиент — в детализацию
        """
        if visits_df is None or visits_df.empty:
            st.warning("⚠️ Нет данных визитов для динамики")
            return
        
        st.subheader("📈 Динамика факта визитов")
        
        # Реальные имена колонок в visits_df (полевые_проекты)
        col_client = 'Имя клиента'
        col_project = 'Код анкеты'
        col_wave = 'Название проекта'
        col_dsm = 'ЗОД'
        col_asm = 'АСС'
        col_rs = 'ЭМ'
        col_region = 'Регион short' if 'Регион short' in visits_df.columns else 'Регион'
        col_status = 'Статус'
        col_date = 'Дата визита'
        
        # Получаем уникальные значения для фильтров
        all_dsm = sorted(visits_df[col_dsm].dropna().unique())
        all_asm = sorted(visits_df[col_asm].dropna().unique())
        all_clients = sorted(visits_df[col_client].dropna().unique())
        all_regions = sorted(visits_df[col_region].dropna().unique())
        
        # Форма с фильтрами
        with st.form("dynamics_filters_form"):
            st.markdown("### 🔍 Фильтры")
            
            col1, col2, col3, col4 = st.columns(4)
            
            with col1:
                dsm_selected = st.multiselect("DSM", all_dsm, key="dynamics_dsm_values")
            with col2:
                asm_selected = st.multiselect("ASM", all_asm, key="dynamics_asm_values")
            with col3:
                region_selected = st.multiselect("Регион", all_regions, key="dynamics_region_values")
            with col4:
                client_selected = st.multiselect("Клиент", all_clients, key="dynamics_client_values")
            
            st.markdown("---")
            st.markdown("### 📊 Детализация")
            
            # 6 колонок для галочек (АСМ убран, так как всегда в таблице)
            col_detail1, col_detail2, col_detail3, col_detail4, col_detail5, col_detail6 = st.columns(6)
            
            with col_detail1:
                show_client = st.checkbox("Клиент", key="dynamics_show_client")
            with col_detail2:
                show_project = st.checkbox("Код проекта", key="dynamics_show_project")
            with col_detail3:
                show_wave = st.checkbox("Волна", key="dynamics_show_wave")
            with col_detail4:
                show_region_detail = st.checkbox("Регионы", key="dynamics_show_region")
            with col_detail5:
                show_dsm = st.checkbox("DSM", key="dynamics_show_dsm")
            with col_detail6:
                show_rs = st.checkbox("RS", key="dynamics_show_rs")
            
            apply_filters = st.form_submit_button("✅ Применить фильтры", type="primary", use_container_width=True)
        
        # Применяем фильтры напрямую к visits_df
        filtered_visits = visits_df.copy()
        
        if dsm_selected:
            filtered_visits = filtered_visits[filtered_visits[col_dsm].isin(dsm_selected)]
        if asm_selected:
            filtered_visits = filtered_visits[filtered_visits[col_asm].isin(asm_selected)]
        if region_selected:
            filtered_visits = filtered_visits[filtered_visits[col_region].isin(region_selected)]
        if client_selected:
            filtered_visits = filtered_visits[filtered_visits[col_client].isin(client_selected)]
        
        if filtered_visits.empty:
            st.warning("⚠️ Нет визитов, соответствующих выбранным фильтрам")
            return
        
        # Формируем group_cols
        # АСМ (col_asm) — всегда в основных строках
        group_cols = [col_asm]  # 'АСС'
        
        if show_client:
            group_cols.append(col_client)   # 'Имя клиента'
        if show_project:
            group_cols.append(col_project)  # 'Код анкеты'
        if show_wave:
            group_cols.append(col_wave)     # 'Название проекта'
        if show_region_detail:
            group_cols.append(col_region)   # 'Регион short'
        if show_dsm:
            group_cols.append(col_dsm)      # 'ЗОД'
        if show_rs:
            group_cols.append(col_rs)       # 'ЭМ'
        
        # Расчет динамики
        dynamics_df = visit_calculator.calculate_dynamics_fact(filtered_visits, calc_params, group_cols)
        
        if dynamics_df.empty:
            st.warning("⚠️ Нет данных для отображения динамики (нет выполненных визитов за период)")
            return
        
        # Фильтруем group_cols - оставляем только те, что есть в dynamics_df
        available_group_cols = [col for col in group_cols if col in dynamics_df.columns]
        
        if not available_group_cols:
            st.warning("⚠️ Нет доступных колонок для группировки в данных динамики")
            return
        
        # Сводная таблица
        pivot_df = dynamics_df.pivot_table(
            index=available_group_cols,
            columns='Дата',
            values='Факт',
            fill_value=0,
            aggfunc='sum'
        )
        
        # Добавляем все даты периода
        start_date = calc_params['start_date']
        end_date = calc_params['end_date']
        all_dates = pd.date_range(start=start_date, end=end_date, freq='D')
        all_dates_str = [d.strftime('%d.%b') for d in all_dates]
        
        # Переименовываем колонки в формат дд.мес
        pivot_df.columns = [col.strftime('%d.%b') if hasattr(col, 'strftime') else str(col) for col in pivot_df.columns]
        
        # Добавляем недостающие даты
        for date_str in all_dates_str:
            if date_str not in pivot_df.columns:
                pivot_df[date_str] = 0
        
        # Сортируем колонки по датам
        try:
            pivot_df = pivot_df.reindex(sorted(pivot_df.columns, key=lambda x: x.split('.')[0].zfill(2)), axis=1)
        except:
            pass
        
        result_df = pivot_df.reset_index()
        
        # Переименовываем колонки для отображения (АСМ — первая)
        display_name_map = {
            col_asm: 'АСМ',              # ← основная колонка
            col_client: 'Клиент',
            col_project: 'Проект',
            col_wave: 'Волна',
            col_dsm: 'DSM',
            col_rs: 'RS',
            col_region: 'Регион'
        }
        result_df = result_df.rename(columns=display_name_map)
        
        # Отображение
        total_fact = dynamics_df['Факт'].sum()
        st.metric("📊 Всего визитов за период", f"{total_fact:,.0f}")
        st.markdown("---")
        
        st.dataframe(result_df, use_container_width=True, hide_index=True)
        
        # Скачивание
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            result_df.to_excel(writer, sheet_name='Динамика_факта', index=False)
        
        st.download_button(
            label="⬇️ Скачать Excel",
            data=output.getvalue(),
            file_name=f"динамика_факта_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary",
            use_container_width=True
        )
    
    def calculate_focus(self, df, aggregation_level='auto'):
        """
        Рассчитывает метрику Фокус по новой логике.
        
        aggregation_level:
            - 'wave': данные на уровне волны (рассчитываем заново)
            - 'aggregated': данные агрегированы выше волны (наследуем)
            - 'auto': определяем автоматически
        """
        if df is None or df.empty:
            return df
        
        df = df.copy()
        
        # Определяем уровень детализации
        has_wave = 'Волна' in df.columns
        is_wave_level = has_wave and (df['Волна'].nunique() > 1 or len(df) == df['Волна'].nunique())
        
        if is_wave_level or aggregation_level == 'wave':
            # === УРОВЕНЬ ВОЛНЫ: рассчитываем фокус ===
            wave_focus = {}
            
            for (project, client, wave), group in df.groupby(['Проект', 'Клиент', 'Волна']):
                plan_total = group['План проекта, шт.'].sum()
                fact_total = group['Факт проекта, шт.'].sum()
                plan_vs_fact = (fact_total / plan_total * 100) if plan_total > 0 else 0
                
                timing_col = 'Утилизация тайминга, %'
                timing = group[timing_col].iloc[0] if timing_col in group.columns and len(group) > 0 else 0
                
                is_focus = (plan_vs_fact < 80) and (timing > 80) and (timing < 100)
                wave_focus[(project, client, wave)] = 'Да' if is_focus else 'Нет'
            
            df['Фокус'] = df.apply(lambda row: wave_focus.get((row['Проект'], row['Клиент'], row['Волна']), 'Нет'), axis=1)
            
        else:
            # === АГРЕГИРОВАННЫЙ УРОВЕНЬ: наследуем фокус (если есть колонка Фокус) ===
            if 'Фокус' not in df.columns:
                df['Фокус'] = 'Нет'
            else:
                # Для уровней выше волны: если хотя бы одна строка в группе имеет 'Да'
                higher_levels = [col for col in ['Клиент', 'Проект'] if col in df.columns]
                if higher_levels:
                    for _, group in df.groupby(higher_levels):
                        if (group['Фокус'] == 'Да').any():
                            df.loc[group.index, 'Фокус'] = 'Да'
        
        return df

    def create_asm_summary_tab(self, data):
        """
        Создает сводную таблицу по ASM для вкладки АСМ
        Структура: Общий итог → ASM Total → клиенты внутри ASM
        """
        if data is None or data.empty:
            st.warning("⚠️ Нет данных для сводной таблицы АСМ")
            return
        
        st.markdown("---")
        st.subheader("📊 Сводная таблица по АСМ")
        st.caption("📌 Основные метрики — по всем проектам | План/Факт продление — только проекты с Продление = 1")
        
        # 1. Проверяем наличие колонки Продление
        if 'Продление' not in data.columns:
            st.warning("⚠️ Колонка 'Продление' не найдена в данных. Сводная таблица недоступна.")
            return
        
        # 2. Переименовываем колонки
        rename_cols = {'ЗОД': 'DSM', 'АСС': 'ASM', 'ЭМ': 'RS'}
        data = data.rename(columns=rename_cols)
        
        if 'ASM' not in data.columns:
            st.warning("⚠️ Колонка 'ASM' (АСС) не найдена в данных")
            return
        
        # 3. Создаем два датафрейма
        df_all = data.copy()  # все проекты
        df_prodlenie = data[data['Продление'] == 1].copy()  # только продление
        
        # 4. Определяем колонки для агрегации (только существующие)
        agg_cols = ['План проекта, шт.', 'Факт проекта, шт.', 'План на дату, шт.']
        if 'Прогноз, шт.' in df_all.columns:
            agg_cols.append('Прогноз, шт.')
        
        existing_agg = [col for col in agg_cols if col in df_all.columns]
        
        if not existing_agg:
            st.warning("⚠️ Нет данных для агрегации")
            return
        
        # 5. Агрегация для основных колонок (из df_all)
        grouped_all = df_all.groupby(['ASM', 'Клиент'])[existing_agg].sum().reset_index()
        
        # 6. Агрегация для продления (из df_prodlenie)
        prodlenie_cols = ['План проекта, шт.', 'Факт проекта, шт.']
        existing_prodlenie = [col for col in prodlenie_cols if col in df_prodlenie.columns]
        
        if df_prodlenie.empty or not existing_prodlenie:
            # Если нет данных с Продление=1, заполняем нулями
            grouped_prodlenie = grouped_all[['ASM', 'Клиент']].copy()
            grouped_prodlenie['План продление'] = 0
            grouped_prodlenie['Факт продление'] = 0
        else:
            grouped_prodlenie = df_prodlenie.groupby(['ASM', 'Клиент'])[existing_prodlenie].sum().reset_index()
            grouped_prodlenie = grouped_prodlenie.rename(columns={
                'План проекта, шт.': 'План продление',
                'Факт проекта, шт.': 'Факт продление'
            })
        
        # 7. Объединяем два датафрейма
        if grouped_all.empty and grouped_prodlenie.empty:
            st.info("ℹ️ Нет данных для отображения")
            return
        
        merged = pd.merge(grouped_all, grouped_prodlenie, on=['ASM', 'Клиент'], how='outer')
        
        # Проверяем, что колонка ASM существует
        if 'ASM' not in merged.columns:
            st.warning("⚠️ Колонка 'ASM' отсутствует после объединения")
            return
        
        merged['План продление'] = merged['План продление'].fillna(0)
        merged['Факт продление'] = merged['Факт продление'].fillna(0)
        
        # Заполняем пропуски в основных колонках
        for col in existing_agg:
            if col in merged.columns:
                merged[col] = merged[col].fillna(0)
        
        # 8. Фильтруем нулевые значения
        numeric_cols = existing_agg + ['План продление', 'Факт продление']
        existing_numeric = [col for col in numeric_cols if col in merged.columns]
        
        if existing_numeric:
            mask = merged[existing_numeric].sum(axis=1) != 0
            merged = merged[mask].copy()
        
        if merged.empty:
            st.info("ℹ️ Нет данных для отображения после фильтрации")
            return
        
        # 9. Рассчитываем метрики
        merged['Отклонение на дату, шт.'] = 0.0
        if 'Факт проекта, шт.' in merged.columns and 'План на дату, шт.' in merged.columns:
            merged['Отклонение на дату, шт.'] = (merged['Факт проекта, шт.'] - merged['План на дату, шт.']).round(1)
        
        merged['Прогноз ВП, %'] = 0.0
        if 'Прогноз, шт.' in merged.columns and 'План проекта, шт.' in merged.columns:
            mask_plan = merged['План проекта, шт.'] > 0
            merged.loc[mask_plan, 'Прогноз ВП, %'] = (
                merged.loc[mask_plan, 'Прогноз, шт.'] / 
                merged.loc[mask_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        merged['Факт ВП, %'] = 0.0
        if 'Факт проекта, шт.' in merged.columns and 'План проекта, шт.' in merged.columns:
            mask_plan = merged['План проекта, шт.'] > 0
            merged.loc[mask_plan, 'Факт ВП, %'] = (
                merged.loc[mask_plan, 'Факт проекта, шт.'] / 
                merged.loc[mask_plan, 'План проекта, шт.'] * 100
            ).round(1)
        
        # 10. Формируем итоговую таблицу
        result_rows = []
        
        # Получаем список ASM (если merged не пустой)
        asm_list = sorted(merged['ASM'].unique()) if not merged.empty else []
        
        # Функция для создания строки итога
        def create_summary_row(label, data_df):
            # Проверка: если data_df пустой, возвращаем строку с нулями
            if data_df.empty:
                return {
                    'ASM': label,
                    'Клиент': '',
                    'План проекта, шт.': 0,
                    'Факт проекта, шт.': 0,
                    'План на сегодня': 0,
                    'Отклонение на дату, шт.': 0.0,
                    'Прогноз ВП, %': 0.0,
                    'Факт ВП, %': 0.0,
                    'План продление': 0,
                    'Факт продление': 0
                }
            
            row = {
                'ASM': label,
                'Клиент': '',
                'План проекта, шт.': data_df['План проекта, шт.'].sum() if 'План проекта, шт.' in data_df.columns else 0,
                'Факт проекта, шт.': data_df['Факт проекта, шт.'].sum() if 'Факт проекта, шт.' in data_df.columns else 0,
                'План на сегодня': data_df['План на дату, шт.'].sum() if 'План на дату, шт.' in data_df.columns else 0,
                'Отклонение на дату, шт.': 0.0,
                'Прогноз ВП, %': 0.0,
                'Факт ВП, %': 0.0,
                'План продление': data_df['План продление'].sum() if 'План продление' in data_df.columns else 0,
                'Факт продление': data_df['Факт продление'].sum() if 'Факт продление' in data_df.columns else 0
            }
            
            row['Отклонение на дату, шт.'] = (row['Факт проекта, шт.'] - row['План на сегодня']).round(1)
            
            plan = row['План проекта, шт.']
            if plan > 0:
                if 'Прогноз, шт.' in data_df.columns:
                    row['Прогноз ВП, %'] = (data_df['Прогноз, шт.'].sum() / plan * 100).round(1)
                row['Факт ВП, %'] = (row['Факт проекта, шт.'] / plan * 100).round(1)
            
            return row
        
        # === 10.1. СЧИТАЕМ ОБЩИЙ ИТОГ (первая строка) ===
        if asm_list:
            all_data = merged[merged['ASM'].isin(asm_list)]
        else:
            all_data = merged
        
        # Добавляем Общий итог
        result_rows.append(create_summary_row('▪️ Общий итог', all_data))
        
        # === 10.2. СТРОКИ ПО ASM ===
        for asm in asm_list:
            asm_data = merged[merged['ASM'] == asm]
            
            if asm_data.empty:
                continue
            
            # Добавляем строку ASM Total
            result_rows.append(create_summary_row(f'▫️ {asm}', asm_data))
            
            # Клиенты внутри ASM (если развернуто)
            if st.session_state.get('asm_show_clients', True):
                client_data = asm_data.sort_values('Клиент')
                for _, row in client_data.iterrows():
                    # Пропускаем клиентов с пустым именем
                    client_name = row.get('Клиент', '')
                    if pd.isna(client_name) or str(client_name).strip() == '':
                        client_name = '(без названия)'
                    
                    result_rows.append({
                        'ASM': '',
                        'Клиент': client_name,
                        'План проекта, шт.': row.get('План проекта, шт.', 0),
                        'Факт проекта, шт.': row.get('Факт проекта, шт.', 0),
                        'План на сегодня': row.get('План на дату, шт.', 0),
                        'Отклонение на дату, шт.': row.get('Отклонение на дату, шт.', 0),
                        'Прогноз ВП, %': row.get('Прогноз ВП, %', 0),
                        'Факт ВП, %': row.get('Факт ВП, %', 0),
                        'План продление': row.get('План продление', 0),
                        'Факт продление': row.get('Факт продление', 0)
                    })
        
        if not result_rows:
            st.info("ℹ️ Нет данных для отображения")
            return
        
        result_df = pd.DataFrame(result_rows)
        
        # ============================================
        # 11. ЧЕК-БОКСЫ ДЛЯ УПРАВЛЕНИЯ ОТОБРАЖЕНИЕМ
        # ============================================
        col1, col2 = st.columns(2)
        
        with col1:
            # Чек-бокс для показа только продления
            show_only_prodlenie = st.checkbox(
                "📋 Только продление",
                value=st.session_state.get('asm_show_only_prodlenie', False),
                key="asm_show_only_prodlenie",
                help="Показывать только строки, где План продление > 0"
            )
        
        with col2:
            # Чек-бокс для развертывания клиентов (вместо кнопки)
            show_clients = st.checkbox(
                "📋 Развернуть клиентов",
                value=st.session_state.get('asm_show_clients', True),
                key="asm_show_clients",
                help="Показывать клиентов внутри ASM"
            )
        
        # === ПРИМЕНЯЕМ ФИЛЬТР ПО ПРОДЛЕНИЮ ===
        if show_only_prodlenie:
            # Оставляем только строки, где План продление > 0
            result_df = result_df[result_df['План продление'] > 0].copy()
            
            if result_df.empty:
                st.info("ℹ️ Нет данных с План продление > 0")
                return
        
        # 12. Отображаем таблицу
        st.dataframe(
            result_df,
            use_container_width=True,
            hide_index=True,
            column_config={
                'ASM': st.column_config.TextColumn('ASM'),
                'Клиент': st.column_config.TextColumn('Клиент'),
                'План проекта, шт.': st.column_config.NumberColumn('План проекта, шт.', format="%.0f"),
                'Факт проекта, шт.': st.column_config.NumberColumn('Факт проекта, шт.', format="%.0f"),
                'План на сегодня': st.column_config.NumberColumn('План на сегодня', format="%.0f"),
                'Отклонение на дату, шт.': st.column_config.NumberColumn('Отклонение на дату, шт.', format="%.1f"),
                'Прогноз ВП, %': st.column_config.NumberColumn('Прогноз ВП, %', format="%.1f%%"),
                'Факт ВП, %': st.column_config.NumberColumn('Факт ВП, %', format="%.1f%%"),
                'План продление': st.column_config.NumberColumn('План продление', format="%.0f"),
                'Факт продление': st.column_config.NumberColumn('Факт продление', format="%.0f"),
            }
        )
        
        # 13. Кнопка скачивания
        output = BytesIO()
        with pd.ExcelWriter(output, engine='openpyxl') as writer:
            result_df.to_excel(writer, sheet_name='Сводная_АСМ', index=False)
        
        st.download_button(
            label="⬇️ Скачать сводную таблицу АСМ",
            data=output.getvalue(),
            file_name=f"сводная_АСМ_{datetime.now().strftime('%Y%m%d_%H%M')}.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="secondary",
            use_container_width=True,
            key="download_asm_summary"
        )
    
# Глобальный экземпляр
dataviz = DataVisualizer()
