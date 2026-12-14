import streamlit as st
import streamlit.components.v1 as components
from PIL import Image
import io
import os
import fitz  # PyMuPDF
import win32com.client as win32
import pythoncom
from datetime import datetime
import re
import glob
import base64

# Directories
save_directory = r"C:\\FSSC\\Multiple Invoice Splitter\\Invoice Split's Output"
single_page_directory = r"C:\\FSSC\\Multiple Invoice Splitter\\Single Split's Output"
double_page_directory = r"C:\\FSSC\\Multiple Invoice Splitter\\Double Split's Output"
triple_page_directory = r"C:\\FSSC\\Multiple Invoice Splitter\\Triple Split's Output"
os.makedirs(triple_page_directory, exist_ok=True)
os.makedirs(double_page_directory, exist_ok=True)
os.makedirs(save_directory, exist_ok=True)
os.makedirs(single_page_directory, exist_ok=True)


# import glob

# def clear_directory_contents(directory):
#     files = glob.glob(os.path.join(directory, '*'))
#     for f in files:
#         try:
#             os.remove(f)
#         except Exception as e:
#             print(f"Failed to delete {f}: {e}")

# # Clear contents of all output directories
# clear_directory_contents(save_directory)
# clear_directory_contents(single_page_directory)
# clear_directory_contents(double_page_directory)
# clear_directory_contents(triple_page_directory)


# Function to clear directory contents
def clear_directory_contents(directory):
    files = glob.glob(os.path.join(directory, '*'))
    for f in files:
        try:
            os.remove(f)
        except Exception as e:
            st.error(f"Failed to delete {f}: {e}")

# Extract images from uploaded files
def extract_images_from_file(file):
    images = []
    file_type = file.type
    if file_type == "application/pdf":
        pdf_bytes = file.read()
        doc = fitz.open(stream=pdf_bytes, filetype="pdf")
        for page in doc:
            pix = page.get_pixmap()
            img = Image.frombytes("RGB", [pix.width, pix.height], pix.samples)
            images.append(img)
        doc.close()
    elif file_type in ["image/tiff", "image/tif"]:
        image = Image.open(file)
        try:
            while True:
                images.append(image.copy())
                image.seek(image.tell() + 1)
        except EOFError:
            pass
    elif file_type in ["image/jpeg", "image/jpg", "image/png"]:
        image = Image.open(file)
        images.append(image.copy())
    return images

# Create PDF from selected pages
def create_pdf_from_pages(image_list, page_numbers):
    pdf_byte_arr = io.BytesIO()
    selected_images = [image_list[i - 1] for i in page_numbers]
    selected_images[0].save(pdf_byte_arr, format='PDF', save_all=True, append_images=selected_images[1:])
    pdf_byte_arr.seek(0)
    return pdf_byte_arr

# # Send email via Outlook
# def send_email_outlook(to_emails, subject, body, attachments):
#     pythoncom.CoInitialize()
#     outlook_app = win32.Dispatch('Outlook.Application')
#     outlook_mail = outlook_app.CreateItem(0)
#     outlook_mail.Subject = subject
#     outlook_mail.To = "; ".join(to_emails)
#     outlook_mail.Body = body
#     for file_path in attachments:
#         outlook_mail.Attachments.Add(file_path)
#     try:
#         outlook_mail.Send()
#         log_message = f"{datetime.now()}: Email sent to {', '.join(to_emails)} with subject '{subject}'.\n"
#     except Exception as e:
#         log_message = f"{datetime.now()}: Failed to send email. Error: {str(e)}\n"
#     pythoncom.CoUninitialize()
#     with open('email_log.txt', 'a') as log_file:
#         log_file.write(log_message)

def send_email_outlook(to_emails, subject, body, attachments):
    pythoncom.CoInitialize()
    sent_files = []
    try:
        outlook_app = win32.Dispatch('Outlook.Application')
        outlook_mail = outlook_app.CreateItem(0)
        outlook_mail.Subject = subject
        outlook_mail.To = "; ".join(to_emails)
        outlook_mail.Body = body
        for file_path in attachments:
            outlook_mail.Attachments.Add(file_path)
            sent_files.append(file_path)
        outlook_mail.Send()
        log_message = f"{datetime.now()}: Email sent to {', '.join(to_emails)} with subject '{subject}'.\n"
        
        # Delete only the files that were attached
        for file_path in sent_files:
            try:
                os.remove(file_path)
            except Exception as delete_error:
                log_message += f"{datetime.now()}: Failed to delete {file_path}. Error: {str(delete_error)}\n"
    except Exception as e:
        log_message = f"{datetime.now()}: Failed to send email. Error: {str(e)}\n"
    finally:
        pythoncom.CoUninitialize()
        with open('email_log.txt', 'a') as log_file:
            log_file.write(log_message)

# Parse grouped page ranges
def parse_advanced_page_ranges(input_str):
    groups = re.findall(r'\((.*?)\)', input_str)
    all_ranges = []
    for group in groups:
        pages = []
        parts = group.split(',')
        for part in parts:
            part = part.strip()
            if '-' in part:
                try:
                    start, end = map(int, part.split('-'))
                    if start <= end:
                        pages.extend(range(start, end + 1))
                except ValueError:
                    continue
            else:
                try:
                    pages.append(int(part))
                except ValueError:
                    continue
        if pages:
            all_ranges.append(pages)
    return all_ranges

# Parse single-page input
# def parse_single_pages(input_str):
#     pages = []
#     parts = input_str.split(',')
#     for part in parts:
#         part = part.strip()
#         if '-' in part:
#             try:
#                 start, end = map(int, part.split('-'))
#                 if start <= end:
#                     pages.extend(range(start, end + 1))
#             except ValueError:
#                 continue
#         else:
#             try:
#                 pages.append(int(part))
#             except ValueError:
#                 continue
#     return pages

def parse_single_pages(input_str):
    pages = []
    ranges = re.findall(r'\((.*?)\)', input_str)

    for r in ranges:
        try:
            start, end = map(int, r.split('-'))
            if start <= end:
                pages.extend(range(start, end + 1))
        except ValueError:
            continue

    return pages


# Parse double-page input
def parse_double_page_groups(input_str):
    ranges = re.findall(r'\((.*?)\)', input_str)
    grouped_pages = []

    for r in ranges:
        try:
            start, end = map(int, r.split('-'))
            if start <= end:
                pages = list(range(start, end + 1))
                for i in range(0, len(pages), 2):
                    group = pages[i:i+2]
                    grouped_pages.append(group)
        except ValueError:
            continue

    return grouped_pages

# Parse triple-page input
def parse_flexible_triple_groups(input_str):
    import re
    groups = re.findall(r'\((.*?)\)', input_str)
    all_page_groups = []

    for group in groups:
        pages = []
        parts = group.split(',')
        for part in parts:
            part = part.strip()
            if '-' in part:
                try:
                    start, end = map(int, part.split('-'))
                    pages.extend(range(start, end + 1))
                except ValueError:
                    continue
            else:
                try:
                    pages.append(int(part))
                except ValueError:
                    continue

        # Split into groups of 3
        i = 0
        while i < len(pages):
            chunk = pages[i:i+3]
            all_page_groups.append(chunk)
            i += 3

    return all_page_groups



def image_to_base64(img):
    buffered = io.BytesIO()
    img.save(buffered, format="PNG")
    return base64.b64encode(buffered.getvalue()).decode()

# Streamlit UI
st.set_page_config(page_title="Multi-Format File Splitter", layout="wide")
st.title("Multi-Format File Splitter")

uploaded_files = st.file_uploader("Upload files (.pdf, .tif, .jpg, .jpeg, .png)", type=["pdf", "tif", "tiff", "jpg", "jpeg", "png"], accept_multiple_files=True)

if uploaded_files:
    all_images = []  
    for file in uploaded_files:
        images = extract_images_from_file(file)
        all_images.extend(images)

    # Enlarged view navigation
    if "current_index" not in st.session_state:
        st.session_state.current_index = 0

    st.markdown("### Enlarged View Navigation")
    col1, col2, col3 = st.columns([1, 2, 1])
    with col1:
        if st.button("⬅️ Previous"):
            st.session_state.current_index = max(0, st.session_state.current_index - 1)
    with col3:
        if st.button("➡️ Next"):
            st.session_state.current_index = min(len(all_images) - 1, st.session_state.current_index + 1)

    with col2:
        st.image(
            all_images[st.session_state.current_index],
            caption=f"Page {st.session_state.current_index + 1}",
            use_container_width=True
        )

    # Horizontal scroll preview
    st.subheader("Preview of All Pages")

    html = """
    <div style="
        display: flex;
        overflow-y: auto;
        white-space: nowrap;
        padding: 10px;
        border: 1px solid #ccc;
    ">
    """

    for i, img in enumerate(all_images):
        img_base64 = image_to_base64(img)
        html += f"""
            <div style="display: inline-block; margin-right: 12px; text-align: center;">
                <img src="data:image/png;base64,{img_base64}"
                    style="height: 850px; border: 1px solid #ddd;" />
                <div>Page {i+1}</div>
            </div>
        """

    html += "</div>"

    components.html(html, height=1000, scrolling=True)


    # for file in uploaded_files:
    #     images = extract_images_from_file(file)
    #     all_images.extend(images)

    # # Enlarged view navigation
    # if "current_index" not in st.session_state:
    #     st.session_state.current_index = 0

    # st.markdown("### Enlarged View Navigation")
    # col1, col2, col3 = st.columns([1, 2, 1])
    # with col1:
    #     if st.button("⬅️ Previous"):
    #         st.session_state.current_index = max(0, st.session_state.current_index - 1)
    # with col3:
    #     if st.button("➡️ Next"):
    #         st.session_state.current_index = min(len(all_images) - 1, st.session_state.current_index + 1)

    # with col2:
    #     st.image(
    #         all_images[st.session_state.current_index],
    #         caption=f"Page {st.session_state.current_index + 1}",
    #         use_container_width=True
    #     )    

    # st.subheader("Preview of All Pages")
    # cols = st.columns(4)
    # for i, img in enumerate(all_images):
    #     with cols[i % 4]:
    #         st.image(img, caption=f"Page {i + 1}", use_container_width=True)
    #         img_base64 = image_to_base64(img)

    
# if uploaded_files:
#     all_images = []
#     for file in uploaded_files:
#         images = extract_images_from_file(file)
#         all_images.extend(images)

#     st.subheader("Preview of All Pages")
#     cols = st.columns(4)
#     for i, img in enumerate(all_images):
#         with cols[i % 4]:
#             st.image(img, caption=f"Page {i + 1}", use_container_width=True)

    # Grouped split
    st.sidebar.header("Split by Grouped Page Ranges")
    page_ranges_input = st.sidebar.text_area("Enter page ranges (e.g., (1-3,4),(5-8))", "")
    if st.sidebar.button("Create PDFs from Groups"):
        page_ranges = parse_advanced_page_ranges(page_ranges_input)
        for i, page_numbers in enumerate(page_ranges):
            if all(1 <= num <= len(all_images) for num in page_numbers):
                pdf_file = create_pdf_from_pages(all_images, page_numbers)
                file_path = os.path.join(save_directory, f"invoice_{i + 1}.pdf")
                with open(file_path, "wb") as f:
                    f.write(pdf_file.getbuffer())
                st.sidebar.success(f"Saved: invoice_{i + 1}.pdf")
    
    # Triple-page split options
    st.sidebar.header("Single-Page Split Options")

    # Split each page
    if st.sidebar.checkbox("Auto split every single pages"):
        if st.sidebar.button("Create Individual PDFs"):
            for i in range(1, len(all_images) + 1):
                pdf_file = create_pdf_from_pages(all_images, [i])
                file_path = os.path.join(single_page_directory, f"single_page_{i}.pdf")
                with open(file_path, "wb") as f:
                    f.write(pdf_file.getbuffer())
            st.sidebar.success(f"{len(all_images)} individual PDFs created.")

    # Single-page split
    single_page_input = st.sidebar.text_input("Enter single-page ranges  (e.g., (1-10),(15,17-20))", "")
    if st.sidebar.button("Create Single-Page PDFs"):
        single_pages = parse_single_pages(single_page_input)
        for page_num in single_pages:
            if 1 <= page_num <= len(all_images):
                pdf_file = create_pdf_from_pages(all_images, [page_num])
                file_path = os.path.join(single_page_directory, f"single_page_{page_num}.pdf")
                with open(file_path, "wb") as f:
                    f.write(pdf_file.getbuffer())
        st.sidebar.success(f"{len(single_pages)} single-page PDFs created.")
    
    
    # Double-page split options
    st.sidebar.header("Double-Page Split Options")

    # Option 1: Auto split every two pages
    if st.sidebar.checkbox("Auto split every two pages"):
        if st.sidebar.button("Create Auto Double-Page PDFs"):
            for i in range(0, len(all_images), 2):
                pages = [i + 1]
                if i + 2 <= len(all_images):
                    pages.append(i + 2)
                pdf_file = create_pdf_from_pages(all_images, pages)
                file_path = os.path.join(double_page_directory, f"auto_double_page_{i // 2 + 1}.pdf")
                with open(file_path, "wb") as f:
                    f.write(pdf_file.getbuffer())
            st.sidebar.success(f"{(len(all_images) + 1) // 2} auto double-page PDFs created.")


    # Option 2: User-defined double-page groups using (1-6),(8-12) format
    custom_double_input = st.sidebar.text_area("Enter double-page ranges (e.g., (1-6),(8-12))", "")
    if st.sidebar.button("Create Double-Page PDFs"):
        custom_groups = parse_double_page_groups(custom_double_input)
        valid_groups = [grp for grp in custom_groups if all(1 <= num <= len(all_images) for num in grp)]

        for i, page_numbers in enumerate(valid_groups):
            pdf_file = create_pdf_from_pages(all_images, page_numbers)
            file_path = os.path.join(double_page_directory, f"custom_double_page_{i + 1}.pdf")
            with open(file_path, "wb") as f:
                f.write(pdf_file.getbuffer())

        st.sidebar.success(f"{len(valid_groups)} custom double-page PDFs created.")

    # Triple-page split options
    st.sidebar.header("Triple-Page Split Options")

    #Option 1: Auto Split Every Three Pages
    if st.sidebar.checkbox("Auto split every three pages"):
        if st.sidebar.button("Create Auto Triple-Page PDFs"):
            for i in range(0, len(all_images), 3):
                pages = [i + 1]
                if i + 2 < len(all_images):
                    pages.append(i + 2)
                if i + 3 <= len(all_images):
                    pages.append(i + 3)
                pdf_file = create_pdf_from_pages(all_images, pages)
                file_path = os.path.join(triple_page_directory, f"auto_triple_page_{i // 3 + 1}.pdf")
                with open(file_path, "wb") as f:
                    f.write(pdf_file.getbuffer())
            st.sidebar.success(f"{(len(all_images) + 2) // 3} auto triple-page PDFs created.")

    #Option 2: User-Defined Triple-Page Groups
    custom_triple_input = st.sidebar.text_area("Enter triple-page ranges (e.g., (1-6),(8-12))", "")
    if st.sidebar.button("Create Triple-Page PDFs"):
        custom_groups = parse_flexible_triple_groups(custom_triple_input)
        valid_groups = [grp for grp in custom_groups if all(1 <= num <= len(all_images) for num in grp)]

        for i, page_numbers in enumerate(valid_groups):
            pdf_file = create_pdf_from_pages(all_images, page_numbers)
            file_path = os.path.join(triple_page_directory, f"custom_triple_page_{i + 1}.pdf")
            with open(file_path, "wb") as f:
                f.write(pdf_file.getbuffer())
        st.sidebar.success(f"{len(valid_groups)} custom triple-page PDFs created.")


    # Delete PDFs
    st.sidebar.header("Delete PDFs")
    # existing_pdfs = [f for f in os.listdir(save_directory) if f.endswith('.pdf')]
    # delete_files = st.sidebar.multiselect("Select PDFs to delete", existing_pdfs)
    # if st.sidebar.button("Delete Selected PDFs"):
    #     for file in delete_files:
    #         os.remove(os.path.join(save_directory, file))
    #     st.sidebar.success("Selected PDFs deleted.")

    if st.sidebar.button("Clear All Output Directories"):
        clear_directory_contents(save_directory)
        clear_directory_contents(single_page_directory)
        clear_directory_contents(double_page_directory)
        clear_directory_contents(triple_page_directory)
        st.sidebar.success("All output directories have been cleared.")
  
    # Email section
    st.sidebar.header("Send Email")
    all_pdf_paths = []
    main_pdfs = [os.path.join(save_directory, f) for f in os.listdir(save_directory) if f.endswith('.pdf')]
    single_pdfs = [os.path.join(single_page_directory, f) for f in os.listdir(single_page_directory) if f.endswith('.pdf')]
    double_pdfs = [os.path.join(double_page_directory, f) for f in os.listdir(double_page_directory) if f.endswith('.pdf')]
    triple_pdfs = [os.path.join(triple_page_directory, f) for f in os.listdir(triple_page_directory) if f.endswith('.pdf')]
    all_pdf_paths.extend(triple_pdfs)
    all_pdf_paths.extend(double_pdfs)
    all_pdf_paths.extend(main_pdfs)
    all_pdf_paths.extend(single_pdfs)

    pdf_display_map = {os.path.basename(path): path for path in all_pdf_paths}
    pdf_display_names = list(pdf_display_map.keys())
    pdf_display_names.insert(0, "Select All")

    selected_pdf_names = st.sidebar.multiselect("Select PDFs to send", options=pdf_display_names)
    selected_pdf_paths = list(pdf_display_map.values()) if "Select All" in selected_pdf_names or not selected_pdf_names else [pdf_display_map[name] for name in selected_pdf_names]


    company_emails = {
        "1020": "APTXTAVDefense@textron.com",
        "1100": "APTXTAV@textron.com",
        "1104": "APTXTAVService@textron.com",
        "1140": "APTXTAVDefense@textron.com",
        "1150": "APTXTAVDefense@textron.com",
        "1202": "apbellmirabel@textron.com",
        "1222": "apbellcalgary@Textron.com",
        "1406": "apkautexavilla@textron.com",
        "1407": "apkautexwindsor@textron.com",
        "1416": "apkautexwindsor@textron.com",
        "1600": "EZGOAP@textron.com",
        "1630": "apezgocad@textron.com",
        "1650": "GSEUSAP@textron.com",
        "1660": "RansomsJacobsenAP@Textron.com",
        "ACAT": "ArcticCatAP@textron.com",
        "BEECHCRAFT": "APTXTAVDefense@textron.com",
        "BPF":  "apbellpineyflats@textron.com",
        "LAWSON": "APTXTAVTAPD@textron.com",
        "TIPL": "tiplap@textron.com",
        "TXT":  "apcorporate@textron.com",
    }

    email_keys = list(company_emails.keys())
    # email_keys.insert(0, "Select All")
    # selected_keys = st.sidebar.multiselect("Select Companys Emails", options=email_keys.insert(0, "Select All"))
    selected_keys = st.sidebar.multiselect("Select Company Emails", options=email_keys)

    if "Select All" in selected_keys:
        selected_emails = list(company_emails.values())
    else:
        selected_emails = [company_emails[k] for k in selected_keys if k in company_emails]

    additional_emails = st.sidebar.text_area("Additional Emails (comma-separated)")
    if additional_emails:
        selected_emails.extend([email.strip() for email in additional_emails.split(',') if email.strip()])

    custom_subject = st.sidebar.text_input("Email Subject", "Invoice PDFs")
    custom_message = st.sidebar.text_area("Email Message", "Please find the attached invoice PDFs.")

    # if selected_emails:
    #     st.sidebar.markdown("### 📧 Preview of Selected Emails")
    # for email in selected_emails:
    #     st.sidebar.write(f"- {email}")
    

    if st.sidebar.button("Send Email"):
        if selected_emails:
            for attachment in selected_pdf_paths:
                send_email_outlook(selected_emails, custom_subject, custom_message, [attachment])
            st.sidebar.success("Emails sent successfully.")
        else:
            st.sidebar.error("No email addresses selected.")
