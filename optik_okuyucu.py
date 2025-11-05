import tkinter as tk
from tkinter import filedialog, ttk, messagebox, Menu
import pandas as pd
import re
import os
from openpyxl.utils import get_column_letter
from matplotlib.figure import Figure
from matplotlib.backends.backend_tkagg import FigureCanvasTkAgg
import numpy as np
from PIL import Image, ImageTk
import sys

def resource_path(relative_path):
    """ Get absolute path to resource, works for dev and for PyInstaller """
    try:
        # PyInstaller creates a temp folder and stores path in _MEIPASS
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)

student_data = []
answer_keys = {}
num_questions = 0
student_id_counter = 0
MAX_QUESTIONS = 100
VALID_GROUPS = ['A', 'B', 'C', 'D', 'E']
MIN_ANSWER_KEY_QUESTIONS = 5

answer_keys_display_var = None
log_text_widget = None
katsayi_var = None
en_yuksek_puan_var = None
en_dusuk_puan_var = None
sinif_ortalamasi_var = None
toplam_ogrenci_var = None
basari_orani_var = None
basarisizlik_orani_var = None
graph_canvas_widget = None
initial_graph_message_label = None
tab3_graph = None
tree = None

is_calculating = False

def _log_internal(msg, tags=None):
    if log_text_widget:
        log_text_widget.configure(state='normal')
        if tags:
            log_text_widget.insert(tk.END, msg + "\n", tags)
        else:
            log_text_widget.insert(tk.END, msg + "\n")
        log_text_widget.see(tk.END)
        log_text_widget.configure(state='disabled')

def log_message(msg, tag=None, show_prefix=True):
    prefix = "BİLGİ: " if show_prefix else ""
    tags_to_apply = []
    if tag: tags_to_apply.append(tag)
    _log_internal(f"{prefix}{msg}", tuple(tags_to_apply) if tags_to_apply else None)

def log_warning(msg, tag=None, show_prefix=True):
    prefix = "UYARI: " if show_prefix else ""
    tags_to_apply = ["warning_tag"]
    if tag: tags_to_apply.append(tag)
    _log_internal(f"{prefix}{msg}", tuple(tags_to_apply))

def log_error(msg, tag=None, show_prefix=True):
    prefix = "HATA: " if show_prefix else ""
    tags_to_apply = ["error_tag"]
    if tag: tags_to_apply.append(tag)
    _log_internal(f"{prefix}{msg}", tuple(tags_to_apply))

def log_raw_message(msg, tag=None):
    tags_to_apply = []
    if tag: tags_to_apply.append(tag)
    _log_internal(msg, tuple(tags_to_apply) if tags_to_apply else None)

def clear_log_by_tag(tag_name):
    if log_text_widget:
        log_text_widget.configure(state='normal')
        ranges = log_text_widget.tag_ranges(tag_name)
        for i in range(len(ranges) - 1, -1, -2):
            start, end = ranges[i - 1], ranges[i]
            log_text_widget.delete(start, end)
        log_text_widget.configure(state='disabled')

def exit_app():
    root.quit()

def about_app():
    messagebox.showinfo("Hakkında",
                        "MAKU ZTYO Optik Okuyucu\nSürüm: 2.1.17 (Minimalist Arayüz)\nBu program öğrenci cevaplarını değerlendirmek için geliştirilmiştir.\nGeliştirici İletişim: denizyollu01@hotmail.com\nBilgi İşlem Katkılarıyla...")

def reset_stats_vars():
    if en_yuksek_puan_var: en_yuksek_puan_var.set("En Yüksek Puan: -")
    if en_dusuk_puan_var: en_dusuk_puan_var.set("En Düşük Puan: -")
    if sinif_ortalamasi_var: sinif_ortalamasi_var.set("Sınıf Ortalaması: -")
    if toplam_ogrenci_var: toplam_ogrenci_var.set("Toplam Girdi: 0")
    if basari_orani_var: basari_orani_var.set("Başarı Oranı %: -")
    if basarisizlik_orani_var: basarisizlik_orani_var.set("Başarısızlık Oranı %: -")

def parse_answer_key_line(line, line_no):
    line = line.strip()
    match = re.search(r'0{4,}([A-E])([A-E]{1,' + str(MAX_QUESTIONS) + '})$', line.upper().replace(" ", ""))
    if match:
        group_char = match.group(1)
        key_str = match.group(2)
        current_key_len = len(key_str)
        if current_key_len > MAX_QUESTIONS:
            log_error(
                f"Cevap Anahtarı (Satır {line_no}, Grup '{group_char}'): Soru sayısı ({current_key_len}) max ({MAX_QUESTIONS}) aşıyor. Atlanacak.",
                tag="file_log")
            return None, None, 0
        if current_key_len < MIN_ANSWER_KEY_QUESTIONS:
            log_warning(
                f"Cevap Anahtarı (Satır {line_no}, Grup '{group_char}'): Soru sayısı ({current_key_len}) min ({MIN_ANSWER_KEY_QUESTIONS}) altında. Atlanacak.",
                tag="file_log")
            return None, None, 0
        return group_char, key_str, current_key_len
    return None, None, 0

def parse_student_line(line_content, line_no, current_num_questions):
    raw_line_preview = line_content.strip()[:70] + ('...' if len(line_content.strip()) > 70 else '')
    student_info = {
        'ad': "Hatalı Satır", 'soyad': "", 'ogr_no': "YOK", 'grup': None,
        'cevaplar': "", 'is_valid_student': False, 'parse_error_message': "",
        'raw_line_preview': raw_line_preview,
        'group_char_treated_as_answer': False,
        'original_line_no': line_no,
        'original_raw_name_part': "",
        'display_name_for_treeview': ""
    }
    line_for_regex = line_content.strip()
    regex_pattern = re.compile(
        r'^(?P<name_part>.*?)'
        r'\s*'
        r'(?P<ogr_no>\d{10})'
        r'(?P<grup>[A-E])'
        r'(?P<cevaplar>.*)$',
        re.IGNORECASE
    )
    match = regex_pattern.search(line_for_regex)
    grup_from_regex = None
    cevaplar_raw = ""

    if not match:
        regex_fallback_pattern = re.compile(
            r'^(?P<name_part_fb>.*?)'
            r'\s*'
            r'(?P<ogr_no_fb>\d{10})'
            r'\s*(?P<cevaplar_fb>.*)$',
            re.IGNORECASE
        )
        match_fallback = regex_fallback_pattern.search(line_for_regex)
        if not match_fallback:
            student_info[
                'parse_error_message'] = "Satır formatı geçersiz (numara, kitapçık veya cevaplar ayrıştırılamadı)."
            num_in_line_match = re.search(r'(\d+)', line_content)
            if num_in_line_match: student_info['ogr_no'] = num_in_line_match.group(1)
            student_info['display_name_for_treeview'] = "[Geçersiz Format]"
            return student_info
        else:
            ogr_no = match_fallback.group('ogr_no_fb')
            cevaplar_raw = match_fallback.group('cevaplar_fb').strip() if match_fallback.group('cevaplar_fb') else ""
            try:
                leading_spaces_fb = len(line_content) - len(line_content.lstrip())
                num_start_in_stripped_fb = match_fallback.start('ogr_no_fb')
                num_start_in_original_fb = leading_spaces_fb + num_start_in_stripped_fb
                name_field_for_processing = line_content[:num_start_in_original_fb].rstrip()
            except:
                name_field_for_processing = match_fallback.group('name_part_fb') if match_fallback.group(
                    'name_part_fb') else ""
            student_info['original_raw_name_part'] = name_field_for_processing
    else:
        ogr_no = match.group('ogr_no')
        grup_from_regex = match.group('grup').upper()
        cevaplar_raw = match.group('cevaplar')
        try:
            leading_spaces = len(line_content) - len(line_content.lstrip())
            num_start_in_stripped = match.start('ogr_no')
            num_start_in_original = leading_spaces + num_start_in_stripped
            name_field_for_processing = line_content[:num_start_in_original].rstrip()
        except:
            name_field_for_processing = match.group('name_part') if match.group('name_part') else ""
        student_info['original_raw_name_part'] = name_field_for_processing

    student_info['ogr_no'] = ogr_no
    student_info['is_valid_student'] = True
    ad_str = "Bilinmiyor"
    soyad_str = "Bilinmiyor"
    if name_field_for_processing.strip():
        name_field_stripped_for_words = name_field_for_processing.strip()
        words_in_stripped = name_field_stripped_for_words.split()
        if len(words_in_stripped) == 1:
            the_word = words_in_stripped[0]
            try:
                idx = name_field_for_processing.index(the_word)
                space_before = idx
                space_after = len(name_field_for_processing) - (idx + len(the_word))
                if space_before > space_after:
                    soyad_str = the_word
                elif space_after > space_before:
                    ad_str = the_word
                else:
                    ad_str = the_word
            except ValueError:
                ad_str = the_word
        elif len(words_in_stripped) > 1:
            soyad_str = words_in_stripped[-1]
            ad_str = " ".join(words_in_stripped[:-1])
    student_info['ad'] = ad_str
    student_info['soyad'] = soyad_str
    temp_ad_for_display = ad_str if ad_str != "Bilinmiyor" else ""
    temp_soyad_for_display = soyad_str if soyad_str != "Bilinmiyor" else ""
    combined_name_parts = []
    if temp_ad_for_display: combined_name_parts.append(temp_ad_for_display)
    if temp_soyad_for_display: combined_name_parts.append(temp_soyad_for_display)
    combined_name_for_display = " ".join(combined_name_parts).strip()
    if combined_name_for_display:
        student_info['display_name_for_treeview'] = combined_name_for_display
    elif student_info['original_raw_name_part'].strip():
        student_info['display_name_for_treeview'] = student_info['original_raw_name_part'].strip()
    else:
        student_info['display_name_for_treeview'] = "[Ad/Soyad Yok]"
    student_info['grup'] = grup_from_regex
    student_info['cevaplar'] = cevaplar_raw.upper()
    student_info['group_char_treated_as_answer'] = False
    if not student_info['is_valid_student'] and not student_info['parse_error_message']:
        student_info['parse_error_message'] = "Bilinmeyen bir nedenle satır geçersiz."
    return student_info

def draw_score_distribution_graph(scores_list):
    global graph_canvas_widget, tab3_graph, initial_graph_message_label, katsayi_var, num_questions
    if graph_canvas_widget: graph_canvas_widget.get_tk_widget().destroy(); graph_canvas_widget = None
    if initial_graph_message_label and initial_graph_message_label.winfo_exists(): initial_graph_message_label.pack_forget(); initial_graph_message_label = None
    if not scores_list:
        if tab3_graph:
            initial_graph_message_label = ttk.Label(tab3_graph,
                                                    text="Puan dağılım grafiği için 'Puanları Hesapla' butonuna basın.",
                                                    font=('Segoe UI', 10), justify=tk.CENTER, wraplength=250)
            initial_graph_message_label.pack(padx=10, pady=10, expand=True, anchor="center")
        return
    try:
        fig = Figure(figsize=(5, 3.8), dpi=90, facecolor='#f0f0f0')
        ax = fig.add_subplot(111)
        max_possible_score_calculated = 100.0
        current_katsayi_str = katsayi_var.get() if katsayi_var else "0"
        if num_questions > 0 and re.fullmatch(r'[+]?\d+(\.\d+)?', current_katsayi_str):
            katsayi_degeri = float(current_katsayi_str)
            if katsayi_degeri > 0: max_possible_score_calculated = num_questions * katsayi_degeri
        graph_upper_limit_data = max(scores_list) if scores_list else 0.0
        effective_max_score = max(max_possible_score_calculated if max_possible_score_calculated > 0 else 100.0, 100.0)
        bin_axis_upper_limit = max(graph_upper_limit_data, effective_max_score)
        bin_width = 10.0
        effective_hist_limit = np.ceil(bin_axis_upper_limit / bin_width) * bin_width
        if effective_hist_limit == 0 and scores_list: effective_hist_limit = bin_width
        bins_for_hist = np.arange(0, effective_hist_limit + bin_width, bin_width)
        if len(bins_for_hist) < 2: bins_for_hist = np.array(
            [0, max(bin_width, effective_hist_limit if effective_hist_limit > 0 else bin_width)])
        ax.hist(scores_list, bins=bins_for_hist, edgecolor='black', color='cornflowerblue', rwidth=0.9)
        ax.set_title('Puan Dağılımı', fontsize=10);
        ax.set_xlabel('Puan Aralığı', fontsize=8);
        ax.set_ylabel('Öğrenci Sayısı', fontsize=8)
        ax.tick_params(axis='both', which='major', labelsize=7);
        ax.grid(axis='y', alpha=0.7, linestyle='--')
        ax.set_xticks(bins_for_hist);
        ax.tick_params(axis='x', rotation=30, labelsize=7);
        fig.tight_layout(pad=0.5)
        if tab3_graph:
            graph_canvas_widget = FigureCanvasTkAgg(fig, master=tab3_graph);
            graph_canvas_widget.draw()
            graph_canvas_widget.get_tk_widget().pack(side=tk.TOP, fill=tk.BOTH, expand=True, padx=5, pady=5)
    except Exception as e:
        log_error(f"Puan dağılım grafiği çizilirken bir sorun oluştu: {e}", tag="calc_log");
        import traceback;
        traceback.print_exc()
        if tab3_graph and (not initial_graph_message_label or not initial_graph_message_label.winfo_exists()):
            initial_graph_message_label = ttk.Label(tab3_graph, text="Grafik çizilemedi.", font=('Segoe UI', 10),
                                                    foreground="red", justify=tk.CENTER, wraplength=250)
            initial_graph_message_label.pack(padx=10, pady=10, expand=True, anchor="center")

def load_students_file():
    global student_data, num_questions, answer_keys, student_id_counter, tree, graph_canvas_widget, initial_graph_message_label, tab3_graph, katsayi_var
    student_data.clear();
    answer_keys.clear();
    num_questions = 0;
    student_id_counter = 0
    if tree:
        for i in tree.get_children(): tree.delete(i)
    if log_text_widget:
        log_text_widget.configure(state='normal');
        log_text_widget.delete('1.0', tk.END);
        log_text_widget.configure(state='disabled')
    if answer_keys_display_var: answer_keys_display_var.set("Cevap Anahtarları: Yüklenmedi")
    reset_stats_vars()
    if graph_canvas_widget: graph_canvas_widget.get_tk_widget().destroy(); graph_canvas_widget = None
    if initial_graph_message_label and initial_graph_message_label.winfo_exists(): initial_graph_message_label.pack_forget(); initial_graph_message_label = None
    if tab3_graph:
        initial_graph_message_label = ttk.Label(tab3_graph,
                                                text="Puan dağılım grafiği için 'Puanları Hesapla' butonuna basın.",
                                                font=('Segoe UI', 10), justify=tk.CENTER, wraplength=250)
        initial_graph_message_label.pack(padx=10, pady=10, expand=True, anchor="center")

    filepath = filedialog.askopenfilename(title="Öğrenci Cevapları TXT Dosyasını Seçin",
                                          filetypes=(("Metin Dosyaları", "*.txt"), ("Tüm Dosyalar", "*.*")))
    if not filepath: log_message("Dosya seçimi iptal edildi.", tag="file_log"); return

    lines, chosen_encoding = None, None
    possible_encodings = ['utf-8', 'utf-8-sig', 'cp1254', 'windows-1254', 'iso-8859-9', 'latin1']
    for enc in possible_encodings:
        try:
            with open(filepath, 'r', encoding=enc) as f:
                lines = f.readlines()
            chosen_encoding = enc;
            log_message(f"'{os.path.basename(filepath)}' dosyası '{chosen_encoding}' kodlaması ile başarıyla okundu.",
                        tag="file_log");
            break
        except UnicodeDecodeError:
            continue
        except Exception as e:
            log_error(f"'{os.path.basename(filepath)}' dosyası okunurken ('{enc}' kodlaması ile) hata: {e}",
                      tag="file_log");
            messagebox.showerror("Dosya Okuma Hatası", f"Dosya okunamadı: {e}");
            return
    if lines is None: log_error(
        f"'{os.path.basename(filepath)}' dosyası desteklenen kodlamaların hiçbiriyle okunamadı.",
        tag="file_log"); messagebox.showerror("Kodlama Hatası", "Dosya okunamadı."); return

    parsed_key_line_numbers = set();
    temp_num_q_from_keys = 0;
    processed_keys_count = 0
    for line_idx, line_content in enumerate(lines):
        line_no = line_idx + 1;
        original_line_stripped = line_content.strip()
        if not original_line_stripped: continue
        key_group_char, key_str_val, key_len = parse_answer_key_line(line_content, line_no)
        if key_group_char and key_str_val:
            if temp_num_q_from_keys == 0:
                temp_num_q_from_keys = key_len
                log_message(
                    f"Sınavdaki toplam soru sayısı {temp_num_q_from_keys} olarak '{key_group_char}' grubu anahtarından (Satır {line_no}) belirlendi.",
                    tag="file_log")
            elif key_len != temp_num_q_from_keys:
                log_error(
                    f"Cevap Anahtarı (Satır {line_no}, Grup '{key_group_char}'): Soru sayısı ({key_len}) genel soru sayısı ({temp_num_q_from_keys}) ile eşleşmiyor! Atlanacak.",
                    tag="file_log")
                parsed_key_line_numbers.add(line_no);
                continue
            if key_group_char not in answer_keys:
                answer_keys[key_group_char] = key_str_val
                log_message(f"'{key_group_char}' grubu için cevap anahtarı (Satır {line_no}) başarıyla yüklendi.",
                            tag="file_log");
                processed_keys_count += 1
            else:
                log_warning(
                    f"'{key_group_char}' grubu için (Satır {line_no}) zaten bir cevap anahtarı yüklenmiş. İlk yüklenen kullanılacak.",
                    tag="file_log")
            parsed_key_line_numbers.add(line_no)

    num_questions = temp_num_q_from_keys
    if not answer_keys: log_error("Dosyada geçerli cevap anahtarı bulunamadı.", tag="file_log"); messagebox.showerror(
        "Hata", "Cevap anahtarı yok."); return
    if num_questions == 0: log_error("Soru sayısı 0. Anahtarlar hatalı olabilir.",
                                     tag="file_log"); messagebox.showerror("Hata", "Soru sayısı 0."); return

    parsed_all_line_numbers = set(parsed_key_line_numbers);
    processed_valid_students_count = 0

    for line_idx, line_content_original in enumerate(lines):
        line_no = line_idx + 1
        if line_no in parsed_key_line_numbers: continue

        student_info_dict = parse_student_line(line_content_original, line_no, num_questions)
        student_id_counter += 1
        student_info_dict['id'] = student_id_counter
        student_info_dict.update({'puan': "-", 'dogru_sayisi': "-", 'yanlis_sayisi': "-", 'bos_sayisi': "-"})
        student_data.append(student_info_dict)

        tree_values = ()
        display_ogr_no = student_info_dict.get('ogr_no', 'YOK')

        current_tags_for_row = []
        is_valid_student_entry = student_info_dict.get('is_valid_student', False)

        if not is_valid_student_entry:
            current_tags_for_row.append('invalid_entry_tag')
            display_name_for_tree = student_info_dict.get('display_name_for_treeview', "[Geçersiz Giriş]")
            if not display_name_for_tree.strip() or display_name_for_tree == "[Ad/Soyad Yok]":
                display_name_for_tree = "[Hatalı Ad/Soyad Alanı]"
            log_prefix = f"Satır {line_no} (ID: {student_id_counter}, No: {display_ogr_no if display_ogr_no != 'YOK' else 'Belirsiz'}):"
            error_msg = student_info_dict.get('parse_error_message', "Satır işlenemedi.")
            log_warning(
                f"{log_prefix} Geçersiz girdi. Neden: {error_msg}. Satır: '{student_info_dict['raw_line_preview']}'",
                tag="file_log")
            tree_values = (student_info_dict['id'], display_name_for_tree, display_ogr_no, "---",
                           student_info_dict.get('raw_line_preview', ''), "-", "-", "-", "-")
        else:
            processed_valid_students_count += 1
            parsed_ad_for_log = student_info_dict.get('ad', "Bilinmiyor")
            parsed_soyad_for_log = student_info_dict.get('soyad', "Bilinmiyor")
            display_name_for_tree = student_info_dict.get('display_name_for_treeview', "[Ad/Soyad Hatalı]")
            original_name_part_val_for_log = student_info_dict.get('original_raw_name_part', "").strip()
            if parsed_ad_for_log == "Bilinmiyor" and parsed_soyad_for_log == "Bilinmiyor" and original_name_part_val_for_log:
                log_warning(
                    f"Öğrenci ID: {student_id_counter} (No: {display_ogr_no}, Satır {line_no}): Ad ve Soyad alanı ('{original_name_part_val_for_log}') anlaşılamadı. 'Bilinmiyor' olarak ayarlandı.",
                    tag="file_log")
            elif parsed_ad_for_log == "Bilinmiyor" and parsed_soyad_for_log != "Bilinmiyor":
                log_warning(
                    f"Öğrenci ID: {student_id_counter} (No: {display_ogr_no}, Satır {line_no}): Ad bilgisi okunamadı veya boş. Soyad: '{parsed_soyad_for_log}'.",
                    tag="file_log")
            elif parsed_ad_for_log != "Bilinmiyor" and parsed_soyad_for_log == "Bilinmiyor":
                log_warning(
                    f"Öğrenci ID: {student_id_counter} (No: {display_ogr_no}, Satır {line_no}): Soyad bilgisi okunamadı veya boş. Ad: '{parsed_ad_for_log}'.",
                    tag="file_log")
            if student_info_dict.get('group_char_treated_as_answer'):
                log_message(
                    f"Öğrenci ID: {student_id_counter} (No: {display_ogr_no}, Satır {line_no}): Potansiyel kitapçık harfi, cevapların bir parçası olarak kabul edildi. Kitapçık '{student_info_dict.get('grup', 'YOK') if student_info_dict.get('grup') else 'YOK'}' olarak ayarlandı.",
                    tag="file_log")
            current_student_answers = student_info_dict.get('cevaplar', '')
            if num_questions > 0 and len(current_student_answers.rstrip()) != num_questions:
                if abs(len(current_student_answers) - num_questions) > num_questions * 0.1:
                    log_warning(
                        f"Öğrenci ID: {student_id_counter} (No: {display_ogr_no}, Satır {line_no}): Cevap uzunluğu ({len(current_student_answers)}) sınav soru sayısı ({num_questions}) ile belirgin şekilde farklı. Puanlama etkilenebilir.",
                        tag="file_log")
            tree_values = (student_info_dict['id'], display_name_for_tree, display_ogr_no,
                           student_info_dict.get('grup') if student_info_dict.get('grup') else "YOK",
                           current_student_answers[:60] + ('...' if len(current_student_answers) > 60 else ''), "-",
                           "-", "-", "-")

        if tree: tree.insert("", tk.END, values=tree_values,
                             tags=tuple(current_tags_for_row))
        parsed_all_line_numbers.add(line_no)

    unparsed_other_lines_count = 0
    for line_idx, line_content_original in enumerate(lines):
        line_no = line_idx + 1
        current_line_stripped_for_check = line_content_original.strip()
        if line_no not in parsed_all_line_numbers and current_line_stripped_for_check:
            unparsed_other_lines_count += 1
            log_warning(f"Satır {line_no}: Tanımlanamayan satır: '{current_line_stripped_for_check[:70]}...'",
                        tag="file_log")

    log_message(
        f"Dosya işleme tamamlandı. {processed_keys_count} anahtar, {processed_valid_students_count} geçerli öğrenci. Toplam {student_id_counter} girdi.",
        tag="file_log")
    if unparsed_other_lines_count > 0: log_warning(f"{unparsed_other_lines_count} satır anlaşılamadı.", tag="file_log")

    display_text = f"Yüklenen Cevap Anahtarları (Sınav {num_questions} Sorudan Oluşmaktadır):\n"
    for gk_disp in sorted(
            answer_keys.keys()): display_text += f"  {gk_disp} Grubu: {answer_keys[gk_disp][:60]}{'...' if len(answer_keys[gk_disp]) > 60 else ''}\n"
    if answer_keys_display_var: answer_keys_display_var.set(display_text.strip())
    if toplam_ogrenci_var: toplam_ogrenci_var.set(
        f"Toplam Girdi: {len(student_data)} (Geçerli Öğr: {processed_valid_students_count})")
    if not processed_valid_students_count and processed_keys_count > 0: log_warning(
        "Anahtarlar yüklendi ancak geçerli öğrenci verisi yok.", tag="file_log")

    if num_questions > 0:
        try:
            auto_katsayi = round(100.0 / num_questions, 3)
            if katsayi_var: katsayi_var.set(str(auto_katsayi)); log_message(
                f"Önerilen puan katsayısı: {auto_katsayi}. 'Puanları Hesapla'ya basın.", tag="file_log")
        except ZeroDivisionError:
            log_error("Soru sayısı 0, katsayı hesaplanamadı.", tag="file_log")
        except Exception as e_katsayi:
            log_error(f"Otomatik katsayı hesaplama hatası: {e_katsayi}", tag="file_log")

def calculate_scores():
    global student_data, num_questions, katsayi_var, tree, is_calculating
    if is_calculating: log_warning("Hesaplama zaten devam ediyor...", tag="calc_log"); return
    is_calculating = True
    clear_log_by_tag("calc_log");
    log_message("Yeni hesaplama başlatılıyor...", tag="calc_log")
    try:
        valid_student_entries_for_calc = [s for s in student_data if s.get('is_valid_student', False)]
        if not valid_student_entries_for_calc:
            messagebox.showerror("Veri Yok", "Hesaplanacak geçerli öğrenci verisi yok.");
            log_error("Geçerli öğrenci verisi yok.", tag="calc_log");
            is_calculating = False;
            return
        if not answer_keys: messagebox.showerror("Anahtar Yok",
                                                 "Cevap anahtarı yüklenmemiş."); is_calculating = False; return
        if num_questions == 0: messagebox.showerror("Soru Sayısı Hatası",
                                                    "Soru sayısı 0."); is_calculating = False; return
        katsayi_str = katsayi_var.get()
        if not re.fullmatch(r'[+]?\d+(\.\d+)?', katsayi_str): messagebox.showerror("Geçersiz Katsayı",
                                                                                   "Geçerli pozitif sayısal katsayı girin."); is_calculating = False; return
        katsayi = float(katsayi_str)
        if katsayi <= 0: messagebox.showerror("Geçersiz Katsayı",
                                              "Katsayı pozitif olmalı."); is_calculating = False; return
        log_message(f"Puanlar, doğru başına {katsayi} katsayısı ile {num_questions} soru üzerinden hesaplanıyor...",
                    tag="calc_log")
        tree_items_map = {int(tree.item(item_id_str)['values'][0]): item_id_str for item_id_str in tree.get_children()
                          if tree.item(item_id_str)['values'] and isinstance(tree.item(item_id_str)['values'][0],
                                                                             (int, str)) and str(
                tree.item(item_id_str)['values'][0]).isdigit()} if tree else {}

        valid_scores = [];
        all_question_correctness = [[] for _ in range(num_questions)]
        for student in student_data:
            ogr_id_internal = student.get('id')
            if not student.get('is_valid_student', False): continue

            student_name_for_tree_update = student.get('display_name_for_treeview',
                                                       f"{student.get('ad', 'Bilinmiyor')} {student.get('soyad', 'Bilinmiyor')}").strip()
            if not student_name_for_tree_update or student_name_for_tree_update == "[Ad/Soyad Yok]":
                student_name_for_tree_update = f"{student.get('ad', 'Bilinmiyor')} {student.get('soyad', 'Bilinmiyor')}".strip()
                if not student_name_for_tree_update: student_name_for_tree_update = "Bilinmiyor Bilinmiyor"

            ogr_no = student.get('ogr_no', 'Numara Yok')
            ogr_grup = student.get('grup');
            ogr_cevaplar_str = student.get('cevaplar', '')
            puan_val, dogru_s, yanlis_s, bos_s = 0.0, 0, 0, num_questions
            student.update({'dogru_sayisi': 0, 'yanlis_sayisi': 0, 'bos_sayisi': num_questions, 'puan': 0.0})
            log_prefix_student = f"Öğrenci ID: {ogr_id_internal} (No: {ogr_no}, Ad: {student_name_for_tree_update}, Satır: {student.get('original_line_no')})"
            if not ogr_grup:
                log_error(f"{log_prefix_student} için kitapçık türü belirtilmemiş. Puanı 0.", tag="calc_log");
                valid_scores.append(0.0)
                for i in range(num_questions): all_question_correctness[i].append(None)
            elif ogr_grup not in answer_keys:
                log_error(f"{log_prefix_student} için '{ogr_grup}' kitapçığına ait anahtar yok. Puanı 0.",
                          tag="calc_log");
                valid_scores.append(0.0)
                for i in range(num_questions): all_question_correctness[i].append(None)
            else:
                correct_key = answer_keys[ogr_grup];
                dogru_temp, yanlis_temp = 0, 0
                processed_answers = ogr_cevaplar_str.ljust(num_questions, ' ')[:num_questions]

                for i in range(num_questions):
                    q_correct = None;
                    ogr_c = processed_answers[i]
                    if ogr_c == ' ':
                        pass
                    elif i < len(correct_key) and ogr_c == correct_key[i]:
                        dogru_temp += 1;
                        q_correct = True
                    elif ogr_c in VALID_GROUPS:
                        yanlis_temp += 1;
                        q_correct = False
                    all_question_correctness[i].append(q_correct)

                dogru_s = dogru_temp;
                yanlis_s = yanlis_temp;
                bos_s = num_questions - (dogru_s + yanlis_s)
                puan_val = round(dogru_s * katsayi, 2)
                student.update(
                    {'dogru_sayisi': dogru_s, 'yanlis_sayisi': yanlis_s, 'bos_sayisi': bos_s, 'puan': puan_val});
                valid_scores.append(puan_val)

            tree_item_id_for_update = tree_items_map.get(ogr_id_internal)
            if tree_item_id_for_update and tree:
                tree.item(tree_item_id_for_update,
                          values=(ogr_id_internal, student_name_for_tree_update, ogr_no,
                                  ogr_grup if ogr_grup else "YOK",
                                  ogr_cevaplar_str[:60] + ('...' if len(ogr_cevaplar_str) > 60 else ''),
                                  dogru_s, yanlis_s, bos_s, puan_val))

        ortalama_puan = 0.0
        if valid_scores:
            max_p, min_p = max(valid_scores), min(valid_scores)
            ortalama_puan = round(sum(valid_scores) / len(valid_scores), 2)
            max_scorers_data = [s for s in valid_student_entries_for_calc if
                                isinstance(s.get('puan'), (int, float)) and s['puan'] == max_p]
            min_scorers_data = [s for s in valid_student_entries_for_calc if
                                isinstance(s.get('puan'), (int, float)) and s['puan'] == min_p]
            max_scorers_display = [s.get('display_name_for_treeview',
                                         f"{s.get('ad', 'Bilinmiyor')} {s.get('soyad', 'Bilinmiyor')}").strip() for s in
                                   max_scorers_data]
            min_scorers_display = [s.get('display_name_for_treeview',
                                         f"{s.get('ad', 'Bilinmiyor')} {s.get('soyad', 'Bilinmiyor')}").strip() for s in
                                   min_scorers_data]
            if en_yuksek_puan_var: en_yuksek_puan_var.set(
                f"En Yüksek Puan: {max_p} ({max_scorers_display[0] if max_scorers_display else 'Bilinmiyor'}{', ...' if len(max_scorers_display) > 1 else ''})")
            if en_dusuk_puan_var: en_dusuk_puan_var.set(
                f"En Düşük Puan: {min_p} ({min_scorers_display[0] if min_scorers_display else 'Bilinmiyor'}{', ...' if len(min_scorers_display) > 1 else ''})")
            if sinif_ortalamasi_var: sinif_ortalamasi_var.set(f"Sınıf Ortalaması: {ortalama_puan}")
            gecme_notu = 50.0;
            gecen_sayisi = sum(1 for p in valid_scores if p >= gecme_notu);
            kalan_sayisi = len(valid_scores) - gecen_sayisi
            if basari_orani_var: basari_orani_var.set(
                f"Başarı Oranı (% >= {gecme_notu:.0f}): {round((gecen_sayisi / len(valid_scores)) * 100, 2) if len(valid_scores) > 0 else 0.0}%")
            if basarisizlik_orani_var: basarisizlik_orani_var.set(
                f"Başarısızlık Oranı (% < {gecme_notu:.0f}): {round((kalan_sayisi / len(valid_scores)) * 100, 2) if len(valid_scores) > 0 else 0.0}%")
            log_message("Sınav istatistikleri güncellendi.", tag="calc_log")
        else:
            reset_stats_vars();
            current_total = toplam_ogrenci_var.get();
            toplam_ogrenci_var.set(current_total)
            log_warning("Geçerli öğrenci puanı yok, istatistikler sıfırlandı.", tag="calc_log")
        if toplam_ogrenci_var: toplam_ogrenci_var.set(
            f"Toplam Girdi: {len(student_data)} (Değerlendirilen: {len(valid_student_entries_for_calc)})")
        question_analysis_summary = []
        if num_questions > 0 and any(any(q is not None for q in q_list) for q_list in all_question_correctness):
            log_raw_message("------------------------------\nSORU BAŞINA DOĞRULUK ANALİZİ:", tag="calc_log")
            for i in range(num_questions):
                responses_for_q = [r for r in all_question_correctness[i] if r is not None];
                num_answered = len(responses_for_q)
                num_correct = sum(1 for r in responses_for_q if r is True);
                accuracy = round((num_correct / num_answered) * 100, 2) if num_answered > 0 else 0.0
                log_message(f"Soru {i + 1}: Doğru: {num_correct}, Cevaplayan: {num_answered}, Yüzde: {accuracy}%",
                            tag="calc_log", show_prefix=False)
                question_analysis_summary.append(
                    {'Soru Numarası': i + 1, 'Doğru Cevap Sayısı': num_correct, 'Cevaplayan Sayısı': num_answered,
                     'Doğruluk Yüzdesi (%)': accuracy})
        else:
            log_message("Soru analizi için yeterli veri yok.", tag="calc_log")
        student_data[:] = [s for s in student_data if not (isinstance(s, dict) and s.get('type') == 'summary')]
        student_data.append({'type': 'summary', 'class_average': ortalama_puan if valid_scores else 'N/A',
                             'question_analysis': question_analysis_summary, 'is_valid_student': False})
        all_scores_for_graph = [s.get('puan') for s in valid_student_entries_for_calc if
                                isinstance(s.get('puan'), (int, float))]
        if all_scores_for_graph:
            log_message(f"Puan dağılım grafiği {len(all_scores_for_graph)} skor ile çizilecek.", tag="calc_log");
            draw_score_distribution_graph(all_scores_for_graph)
        else:
            log_message("Geçerli skor yok, grafik boş çizilecek.", tag="calc_log");
            draw_score_distribution_graph([])
        log_message("Tüm hesaplamalar ve istatistikler tamamlandı.", tag="calc_log")
    except Exception as e_outer:
        log_error(f"Puan hesaplama hatası: {e_outer}", tag="calc_log");
        import traceback;
        log_error(f"Detay:\n{traceback.format_exc()}", tag="calc_log")
    finally:
        is_calculating = False;
        log_message("Puan hesaplama fonksiyonu tamamlandı.", tag="calc_log", show_prefix=False)

def auto_adjust_column_width(worksheet):
    for col in worksheet.columns:
        max_length = 0;
        column = col[0].column_letter
        for cell in col:
            try:
                if cell.value: max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        adjusted_width = (max_length + 2) if max_length > 0 else 12
        worksheet.column_dimensions[column].width = adjusted_width

def export_to_excel():
    global student_data
    students_to_export = [s for s in student_data if
                          s.get('is_valid_student', False) and 'ogr_no' in s and s.get('puan') != "-" and s.get(
                              'puan') is not None]
    if not students_to_export: messagebox.showerror("Veri Yok", "Dışa aktarılacak geçerli öğrenci verisi yok."); return
    filepath = filedialog.asksaveasfilename(defaultextension=".xlsx", filetypes=(("Excel Dosyaları", "*.xlsx"),),
                                            title="Sonuçları Excel'e Kaydet")
    if not filepath: log_message("Excel aktarımı iptal edildi.", tag="file_log"); return
    try:
        df_students = pd.DataFrame(students_to_export)
        df_students['Ad Soyad'] = (df_students['ad'].fillna('') + ' ' + df_students['soyad'].fillna('')).str.strip()
        df_students.loc[
            df_students['Ad Soyad'].isin(
                ['Bilinmiyor Bilinmiyor', 'Bilinmiyor', '', '[Ad/Soyad Yok]']), 'Ad Soyad'] = 'Bilinmiyor Bilinmiyor'
        if 'grup' in df_students.columns:
            df_students['grup'] = df_students['grup'].fillna('YOK')
        else:
            df_students['grup'] = 'YOK'

        excel_cols_config = [('id', 'ID'), ('Ad Soyad', 'Ad Soyad'), ('ogr_no', 'Numara'), ('grup', 'Kitapçık'),
                             ('cevaplar', 'Cevaplar'), ('dogru_sayisi', 'Doğru'), ('yanlis_sayisi', 'Yanlış'),
                             ('bos_sayisi', 'Boş'), ('puan', 'Puan')]
        cols_select, new_names = [], []
        for orig, new in excel_cols_config:
            if orig in df_students.columns: cols_select.append(orig); new_names.append(new)
        if not cols_select: log_error("Excel için uygun sütun yok."); messagebox.showerror("Sütun Hatası",
                                                                                           "Aktarılacak sütun bulunamadı."); return
        df_export = df_students[cols_select].copy();
        df_export.columns = new_names

        df_obs = pd.DataFrame()
        if 'Numara' in df_export.columns and 'Puan' in df_export.columns:
            df_export_copy_for_obs = df_export.copy()
            df_export_copy_for_obs['Puan'] = pd.to_numeric(df_export_copy_for_obs['Puan'], errors='coerce')
            valid_obs = df_export_copy_for_obs.dropna(subset=['Puan', 'Numara']).copy()
            if not valid_obs.empty: df_obs['Ogrenci Numarasi'] = valid_obs['Numara']; df_obs['Puan'] = valid_obs['Puan']

        summary_info = next((s for s in student_data if isinstance(s, dict) and s.get('type') == 'summary'), None)

        with pd.ExcelWriter(filepath, engine='openpyxl') as writer:
            df_export.to_excel(writer, sheet_name='Öğrenci Sonuçları', index=False)
            auto_adjust_column_width(writer.sheets['Öğrenci Sonuçları']);
            log_message("Excel: 'Öğrenci Sonuçları' yazıldı.", tag="file_log")

            if summary_info:
                df_q_analysis = pd.DataFrame(summary_info.get('question_analysis', []))
                if not df_q_analysis.empty:
                    if 'Doğruluk Yüzdesi (%)' in df_q_analysis.columns:
                        df_q_analysis['Doğruluk Yüzdesi (%)'] = df_q_analysis['Doğruluk Yüzdesi (%)'].round(2)

                    df_sum_stats = pd.DataFrame(
                        {'İstatistik': ['Sınıf Ortalaması'], 'Değer': [summary_info.get('class_average', 'N/A')]})
                    df_sum_stats.to_excel(writer, sheet_name='Analiz ve Özet', index=False, startrow=0)
                    df_q_analysis.to_excel(writer, sheet_name='Analiz ve Özet', index=False,
                                           startrow=df_sum_stats.shape[0] + 2)
                    auto_adjust_column_width(writer.sheets['Analiz ve Özet']);
                    log_message("Excel: 'Analiz ve Özet' yazıldı.", tag="file_log")

            if not df_obs.empty:
                df_obs.to_excel(writer, sheet_name='OBS Ekleme', index=False)
                auto_adjust_column_width(writer.sheets['OBS Ekleme']);
                log_message("Excel: 'OBS Ekleme' yazıldı.", tag="file_log")
            else:
                log_message("Excel: 'OBS Ekleme' için veri bulunamadı.", tag="file_log")

        log_message(f"Veriler '{os.path.basename(filepath)}' dosyasına aktarıldı.", tag="file_log")
        messagebox.showinfo("Dışa Aktarma Başarılı", f"Sonuçlar '{os.path.basename(filepath)}' dosyasına aktarıldı.")
    except Exception as e_excel:
        log_error(f"Excel aktarma hatası: {e_excel}", tag="file_log");
        messagebox.showerror("Excel Aktarma Hatası",
                             f"Sorun: {e_excel}");
        import \
            traceback;
        traceback.print_exc()

root = tk.Tk()
root.title("Optik Okuyucu | MAKU ZTYO | v2.1.17")

try:
    # Pencere başlık çubuğu ikonu için 'setup_logo.ico' kullanılacak
    window_icon_file = "setup_logo.ico" # <<< DEĞİŞİKLİK BURADA
    root.iconbitmap(resource_path(window_icon_file))
except tk.TclError:
    # Eğer ikon dosyası bulunamazsa veya formatı yanlışsa loglayabilirsiniz.
    print(f"UYARI: Pencere ikonu '{window_icon_file}' yüklenemedi veya bulunamadı.")
    # log_warning(f"Pencere ikonu '{window_icon_file}' yüklenemedi veya bulunamadı.", show_prefix=False) # Kendi log fonksiyonunuzu kullanabilirsiniz
except Exception as e:
    print(f"UYARI: Pencere ikonu yüklenirken bir hata oluştu: {e}")
    # log_error(f"Pencere ikonu yüklenirken bir hata oluştu: {e}", show_prefix=False) # Kendi log fonksiyonunuzu kullanabilirsiniz

root.geometry("1350x850")

style = ttk.Style()
style.theme_use('clam')

style.configure("TLabel", padding=2, font=('Segoe UI', 9))
style.configure("TButton", padding=5, font=('Segoe UI', 9))

style.configure("Treeview.Heading",
                font=('Segoe UI', 10, 'bold'),
                background="#E1E1E1",
                foreground="black",
                padding=(6, 6),
                relief="groove",
                borderwidth=1
                )
style.map("Treeview.Heading",
          relief=[('active', 'groove'), ('pressed', 'sunken')],
          background=[('active', '#D8D8D8')])

style.configure("Treeview",
                rowheight=30,
                font=('Calibri', 11),
                background="white",
                fieldbackground="white",
                foreground="black"
                )

menubar = Menu(root);
filemenu = Menu(menubar, tearoff=0)
filemenu.add_command(label="TXT Dosyasını Yükle", command=load_students_file, accelerator="Ctrl+O")
filemenu.add_command(label="Sonuçları Excel'e Aktar", command=export_to_excel, accelerator="Ctrl+S")
filemenu.add_separator();
filemenu.add_command(label="Çıkış", command=exit_app, accelerator="Ctrl+Q")
menubar.add_cascade(label="Dosya", menu=filemenu);
helpmenu = Menu(menubar, tearoff=0)
helpmenu.add_command(label="Hakkında", command=about_app);
menubar.add_cascade(label="Yardım", menu=helpmenu)
root.config(menu=menubar);
root.bind_all("<Control-o>", lambda e: load_students_file());
root.bind_all("<Control-s>", lambda e: export_to_excel());
root.bind_all("<Control-q>", lambda e: exit_app())

top_controls_frame = ttk.Frame(root);
top_controls_frame.pack(fill=tk.X, padx=10, pady=(5, 0))
ttk.Button(top_controls_frame, text="TXT Dosyası Yükle", command=load_students_file).pack(side=tk.LEFT, padx=(0, 5),
                                                                                          pady=5)
calc_katsayi_frame = ttk.Frame(top_controls_frame);
calc_katsayi_frame.pack(side=tk.LEFT, padx=5, pady=5)
ttk.Label(calc_katsayi_frame, text="Puan Katsayısı (Doğru başına):").pack(side=tk.LEFT, padx=(0, 2))
katsayi_var = tk.StringVar(value="4");
katsayi_entry = ttk.Entry(calc_katsayi_frame, textvariable=katsayi_var, width=6, font=('Segoe UI', 9));
katsayi_entry.pack(side=tk.LEFT, padx=(0, 5))
ttk.Button(calc_katsayi_frame, text="Puanları Hesapla", command=calculate_scores).pack(side=tk.LEFT)
ttk.Button(top_controls_frame, text="Sonuçları Excel'e Aktar", command=export_to_excel).pack(side=tk.LEFT, padx=5,
                                                                                             pady=5)

answer_keys_display_var = tk.StringVar(value="Cevap Anahtarları: Henüz bir dosya yüklenmedi.")
key_display_outer_frame = ttk.Frame(root, padding=(5, 0, 5, 5));
key_display_outer_frame.pack(fill=tk.X, padx=10, pady=0)
key_display_frame = ttk.LabelFrame(key_display_outer_frame, text=" Yüklenen Cevap Anahtarları ve Soru Sayısı ");
key_display_frame.pack(fill=tk.X)
ttk.Label(key_display_frame, textvariable=answer_keys_display_var, anchor="nw", justify=tk.LEFT, wraplength=1300,
          font=('Consolas', 9)).pack(fill=tk.X, padx=5, pady=5)

main_paned_window = ttk.PanedWindow(root, orient=tk.HORIZONTAL);
main_paned_window.pack(fill=tk.BOTH, expand=True, padx=10, pady=5)
tree_frame_outer = ttk.Frame(main_paned_window);
main_paned_window.add(tree_frame_outer, weight=70)
tree_frame = ttk.Frame(tree_frame_outer);
tree_frame.pack(fill=tk.BOTH, expand=True)

cols = ('ID', 'Ad Soyad', 'Numara', 'Kitapçık', 'Cevaplar/Durum', 'Doğru', 'Yanlış', 'Boş', 'Puan')
tree = ttk.Treeview(tree_frame, columns=cols, show='headings')

tree.tag_configure('invalid_entry_tag', background='#FFD1D1', foreground='#A00000')

col_configs = {'ID': {'width': 45, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Ad Soyad': {'width': 220, 'anchor': tk.W, 'stretch': tk.YES},
               'Numara': {'width': 95, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Kitapçık': {'width': 65, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Cevaplar/Durum': {'width': 320, 'anchor': tk.W, 'stretch': tk.YES},
               'Doğru': {'width': 55, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Yanlış': {'width': 55, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Boş': {'width': 55, 'anchor': tk.CENTER, 'stretch': tk.NO},
               'Puan': {'width': 75, 'anchor': tk.E, 'stretch': tk.NO}}
for col_name in cols: cfg = col_configs.get(col_name, {}); tree.heading(col_name, text=col_name,
                                                                        anchor=cfg.get('anchor_heading',
                                                                                       tk.CENTER)); tree.column(
    col_name, width=cfg.get('width', 80), minwidth=cfg.get('minwidth', 40), anchor=cfg.get('anchor', tk.W),
    stretch=cfg.get('stretch', tk.NO))

vsb = ttk.Scrollbar(tree_frame, orient="vertical", command=tree.yview);
vsb.pack(side='right', fill='y')
hsb = ttk.Scrollbar(tree_frame, orient="horizontal", command=tree.xview);
hsb.pack(side='bottom', fill='x')
tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set);
tree.pack(fill=tk.BOTH, expand=True)

right_details_outer_frame = ttk.Frame(main_paned_window);
main_paned_window.add(right_details_outer_frame, weight=30)
right_details_frame = ttk.Frame(right_details_outer_frame);
right_details_frame.pack(fill=tk.BOTH, expand=True)
notebook = ttk.Notebook(right_details_frame);
notebook.pack(fill=tk.BOTH, expand=True, pady=(0, 5))

tab1_errors = ttk.Frame(notebook, padding=5);
notebook.add(tab1_errors, text='İşlem Kayıtları')
log_text_widget = tk.Text(tab1_errors, height=10, wrap=tk.WORD, font=("Consolas", 9), relief="sunken", borderwidth=1,
                          state='disabled', bg="#FFFFE0")
log_text_widget.pack(fill=tk.BOTH, expand=True)
log_text_widget.tag_configure("warning_tag", foreground="#FF8C00", font=("Consolas", 9, "bold"));
log_text_widget.tag_configure("error_tag", foreground="red", font=("Consolas", 9, "bold"))
log_text_widget.tag_configure("calc_log");
log_text_widget.tag_configure("file_log")

style.configure("Stats.TFrame", padding=10, relief="groove", borderwidth=1)
style.configure("Stats.TLabel", font=('Segoe UI', 9, 'normal'));
tab2_stats = ttk.Frame(notebook, padding=10, style="Stats.TFrame");
notebook.add(tab2_stats, text='Sınav İstatistikleri')
en_yuksek_puan_var = tk.StringVar(value="En Yüksek Puan: -");
en_dusuk_puan_var = tk.StringVar(value="En Düşük Puan: -");
sinif_ortalamasi_var = tk.StringVar(value="Sınıf Ortalaması: -")
toplam_ogrenci_var = tk.StringVar(value="Toplam Girdi: 0");
basari_orani_var = tk.StringVar(value="Başarı Oranı (%): -");
basarisizlik_orani_var = tk.StringVar(value="Başarısızlık Oranı (%): -")
ttk.Label(tab2_stats, textvariable=toplam_ogrenci_var, style="Stats.TLabel").pack(anchor="w", pady=2);
ttk.Label(tab2_stats, textvariable=sinif_ortalamasi_var, style="Stats.TLabel").pack(anchor="w", pady=2)
ttk.Label(tab2_stats, textvariable=en_yuksek_puan_var, style="Stats.TLabel").pack(anchor="w", pady=2);
ttk.Label(tab2_stats, textvariable=en_dusuk_puan_var, style="Stats.TLabel").pack(anchor="w", pady=2)
ttk.Label(tab2_stats, textvariable=basari_orani_var, style="Stats.TLabel").pack(anchor="w", pady=2);
ttk.Label(tab2_stats, textvariable=basarisizlik_orani_var, style="Stats.TLabel").pack(anchor="w", pady=2)

tab3_graph = ttk.Frame(notebook, padding=5);
notebook.add(tab3_graph, text='Puan Dağılım Grafiği')
if tab3_graph: initial_graph_message_label = ttk.Label(tab3_graph,
                                                       text="Puan dağılım grafiği için 'Puanları Hesapla' butonuna basın.",
                                                       font=('Segoe UI', 10), justify=tk.CENTER,
                                                       wraplength=250); initial_graph_message_label.pack(padx=10,
                                                                                                         pady=10,
                                                                                                         expand=True,
                                                                                                         anchor="center")
logo_frame = ttk.Frame(right_details_frame);
logo_frame.pack(side=tk.BOTTOM, fill=tk.X, pady=(5, 10), anchor=tk.CENTER)
logo_image_path = resource_path("maku_logo.png")

try:

    original_image = Image.open(logo_image_path)


    max_width = 200
    img_width, img_height = original_image.size
    if img_width > max_width:
        ratio = max_width / img_width
        new_height = int(img_height * ratio)
        resized_image = original_image.resize((max_width, new_height), Image.Resampling.LANCZOS)
    else:
        resized_image = original_image

    logo_photo = ImageTk.PhotoImage(resized_image)


    logo_label = tk.Label(logo_frame, image=logo_photo,
                          background=style.lookup('TFrame', 'background'))
    logo_label.image = logo_photo
    logo_label.pack(pady=5)

except FileNotFoundError:
    log_error(f"Logo dosyası bulunamadı: {logo_image_path}", show_prefix=False)

    ttk.Label(logo_frame, text="[Logo Yüklenemedi]", foreground="red").pack()
except Exception as e:
    log_error(f"Logo yüklenirken hata oluştu: {e}", show_prefix=False)
    ttk.Label(logo_frame, text="[Logo Hatası]", foreground="red").pack()


reset_stats_vars();
log_message("Programa hoş geldiniz. Lütfen TXT dosyasını yükleyin.", tag="file_log")
root.mainloop()