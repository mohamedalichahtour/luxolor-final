import eel

# Liste EXPLICITE de toutes les fonctions exposées
# PyInstaller doit voir ces imports directs

def expose_all_functions():
    """Force l'exposition de toutes les fonctions eel"""
    from main import (
        choose_excel_file,
        launch_process,
        get_failed_entries,
        retry_send,
        delete_excel_row,
        list_excel_sheets,
        correct_excel_num,
        add_excel_row,
        map_pdf_entry,
        rename_local_pdf_only,
        list_pdfs,
        check_chromedriver_update,
        update_chromedriver,
        get_system_info,
        get_employees  # ← LA FONCTION PROBLÉMATIQUE
    )
    
    # Forcer l'exposition
    eel._exposed_functions.update({
        'choose_excel_file': choose_excel_file,
        'launch_process': launch_process,
        'get_failed_entries': get_failed_entries,
        'retry_send': retry_send,
        'delete_excel_row': delete_excel_row,
        'list_excel_sheets': list_excel_sheets,
        'correct_excel_num': correct_excel_num,
        'add_excel_row': add_excel_row,
        'map_pdf_entry': map_pdf_entry,
        'rename_local_pdf_only': rename_local_pdf_only,
        'list_pdfs': list_pdfs,
        'check_chromedriver_update': check_chromedriver_update,
        'update_chromedriver': update_chromedriver,
        'get_system_info': get_system_info,
        'get_employees': get_employees
    })
