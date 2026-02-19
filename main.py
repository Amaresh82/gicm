
import streamlit as st
import pandas as pd
import pyodbc
import os
from openpyxl import load_workbook, Workbook
from datetime import datetime
from streamlit_option_menu import option_menu
from openai import OpenAI
import google.generativeai as genai


data = pd.DataFrame({
    'lat': [19.4795],
    'lon': [84.7570]
})

import streamlit as st

 

#######Background Color###############
def apply_college_theme():
    st.markdown(
        """
        <style>
        /* Main background */
        .stApp {
            background-color: #F8F9FA;
        }

        /* Sidebar background */
        [data-testid="stSidebar"] {
            background-color: #1B263B !important;
        }

        /* FIX: Force all text inside the sidebar to be WHITE */
        [data-testid="stSidebar"] .stText, 
        [data-testid="stSidebar"] label, 
        [data-testid="stSidebar"] .stMarkdown,
        [data-testid="stSidebar"] p,
        [data-testid="stSidebar"] span {
            color: white !important;
        }

        /* FIX: Make radio button options white */
        [data-testid="stSidebar"] div[role="radiogroup"] label {
            color: white !important;
        }

        /* FIX: Make the sidebar title/header white */
        [data-testid="stSidebar"] h1, 
        [data-testid="stSidebar"] h2, 
        [data-testid="stSidebar"] h3 {
            color: white !important;
        }
        
        /* Optional: Change the hover effect on sidebar items */
        [data-testid="stSidebar"] [data-testid="stWidgetLabel"] {
            color: white !important;
        }
        </style>
        """,
        unsafe_allow_html=True
    )
#######End: Background Color###############

####### ALUMNI PAGE ###############

########## Function to connect and save to .mdb###########

def save_to_access(name, email, major, message):
    try:
        # Connection string for Microsoft Access (.mdb)
        # Ensure the file path is correct
        conn_str = (
            r'DRIVER={Microsoft Access Driver (*.mdb, *.accdb)};'
            r'DBQ=.C:/Users/AMARESH/Desktop/AI/New folder/College_Database.accdb;'
        )
        conn = pyodbc.connect(conn_str)
        cursor = conn.cursor()
        
        # SQL Command to insert data
        query = "INSERT INTO Enquiries (StudentName, Email, Major, Message) VALUES (?, ?, ?, ?)"
        cursor.execute(query, (name, email, major, message))
        
        conn.commit()
        conn.close()
        return True
    except Exception as e:
        st.error(f"Database Error: {e}")
        return False
############End of function to connect and save to .mdb############


########## Function to connect and save to .xlsx ###########

def save_to_excel(name, email, major, Source, message):
    filename = "admissions_data.xlsx"
    current_time = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    # Create a list for the new row
    new_data = [name, email, major, Source, message, current_time]
    
    # Check if the file exists
    if not os.path.exists(filename):
        # Create a new workbook and add headers
        wb = Workbook()
        ws = wb.active
        ws.append(["Student Name", "Email", "Major", "Source","Message","Date & Time"])
        wb.save(filename)
    
    # Load the workbook and append the new data
    wb = load_workbook(filename)
    ws = wb.active
    ws.append(new_data)
    wb.save(filename)############End of function to connect and save to .xlsx ############

########################Page configuration#########################
 
st.set_page_config(page_title="Gayatri Institute of Computer & Management", page_icon="🎓", layout="centered",
                   initial_sidebar_state="expanded")
# 1. Create the horizontal menu
#selected = option_menu(
    #menu_title=None,  # required
    #options=["Home", "About", "Departments", "Admissions", "Alumni"],  # required
    #icons=["house", "info-circle", "building", "mortarboard", "people"],  # optional
    #menu_icon="cast",  # optional
    #default_index=0,  # optional
    #orientation="horizontal",
#)

# 2. Display content based on selection
#if selected == "Home":
    #st.title(f"You have selected {selected}")
#elif selected == "About":
    #st.title(f"You have selected {selected}")
    
# --- NAVIGATION ---
page = st.sidebar.selectbox("  Navigate  ", ["Home", "About","Departments", "Admissions", "Alumni","Carrier","Faculty","Contact" ])
 
# --- HOME PAGE ---
if page == "Home":
    st.title("🏛️       Gayatri Institute of Computer & Management")
    st.subheader("Empowering the next generation of innovators")
    
    st.image("data:image/jpeg;base64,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", 
             caption="An investment in knowledge pays the best interest")
    
    
    col1, col2 = st.columns(2)
    with col1:
        st.write("### Our Mission")
        st.info("To provide world-class education through hands-on learning and research excellence.")
    with col2:
        st.write("### Quick Stats")
        st.metric(label="Student Population", value="100+")
        st.metric(label="Faculty Members", value="10")

# --- DEPARTMENTS ---
elif page == "Departments":
    st.title("📚 Academic Departments")
    
    dept = st.selectbox("Select a Department", ["Bachelor of Computer Science", "Bachelor of Computer Applications", "Bachelor of Arts", "Bachelor of Commerce"])
    
    if dept == "Bachelor of Computer Science":
        st.write("### Department of CS")
        #st.write("Software Engineering.", "Web Developer","Designer")
        st.table(pd.DataFrame({
            "Course": ["Software Engineering.", "Web Developer","Designer"],
            "Credits": [4, 3, 3]
        }))
    elif dept == "Bachelor of Computer Applications":
        st.write("### Department of BCA")
        #st.write("core computer science", "Programming Fundamentals (C, Java, Python)","Data Structures & Algorithms","Database Management Systems (DBMS)","Networking, AI, and Cloud Computing")
        st.table(pd.DataFrame({
            "Course": ["Core Computer Science", "Programming Fundamentals (C, Java, Python)","Data Structures & Algorithms","Database Management Systems (DBMS)","Networking, AI, and Cloud Computing"],
            "Credits": [4, 3, 3, 3, 3]
        }))
    elif dept == "Bachelor of Arts":
        st.write("### Department of BA")
        #st.write("Education", "History","Political Science","Economics")
        st.table(pd.DataFrame({
            "Course": ["Education", "History","Political Science","Economics"],
            "Credits": [4, 3, 3, 3 ]
        }))

# --- ADMISSIONS ---

elif page == "Admissions":
    st.title("📝 Admission Inquiry")
    st.write("Ready to join us? Fill out the form below.")
    
    with st.form("admission_form"):
        name = st.text_input("Full Name")
        email = st.text_input("Email Address")
        major = st.selectbox("Interested Major", ["B.Sc", "BAC", "BA", "B.Com"])
        
        source = st.selectbox(
        "Where did you hear about our college?",
        ["Facebook", "X (Twitter)", "Instagram", "Google", "Newspaper", "Friends/Family"]
    )
        message = st.text_area("Why do you want to join us?")
        
        submitted = st.form_submit_button("Submit Application")
        #if submitted:
            #st.success(f"Thank you, {name}! Our team will contact you at {email} soon.")
        if submitted:
            if name and email:
                save_to_excel(name, email, major, source, message)
                st.success(f"Success! {name}, your inquiry has been recorded in our Excel database.")
            else:
                st.error("Please provide at least a name and email.")
                
# --- ALUMINI --- 

# --- ABOUT --- 
elif page == "About":
    st.write("<h1 style='text-align: center; color: #3C60E2;'> About <h1>", unsafe_allow_html=True)
    
    st.write("GAYATRI INSTITUTE OF COMPUTER & MANAGEMENT is recognised by Govt. of Odisha, Affiliated to Berhampur University since 2010. The college campus is situated at Vidyakunj, Rangunipalli, Via : Samarjhola which is 14 KM from Silkcity Berhampur and 9 KM from Hinjilicut. The Corporate office is located at Infront of Brundaban Vidyapeeth,Hinjilicut, Dist : Ganjam (odisha)  761102. It is also an Authorised Learning Centre of Odisha Knowledge Corporation(OKCL), Odisha  and MKCL,Maharastra since 2012.")
    st.write("<h1 style='text-align: center; background-color: darkblue; color: #ffffff;'>MESSAGE FROM THE CHAIRMAN <h1>", unsafe_allow_html=True)
    st.write("<p style='text-align: center; font-size: 20px; color: #3C60E2;'>Welcome to Gayatri Institute of Computer & Management <p>", unsafe_allow_html=True)
    # Create two columns: 1 part for the photo, 2 parts for the text
    st.divider()
    col1, col2 = st.columns([1, 2])
    with col1:
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Chairman.jpg", caption="Hon'ble Chairman")
    with col2:
        st.write("<p style='text-align: center; background-color: #ADD8E6; font-size: 20px; color: #3C60E2;'>On behalf of administration, faculty, and staff, I welcome you to the GICM <p>", unsafe_allow_html=True)
        
        st.write("""Dear Students,

I would like to express my appreciation for your interest in the Gayatri Institute of Computer and Mangement (GICM)

If you want to be a part of our organization, we believe it would result in a dramatic and auspicious change in the direction of your life. And after graduation, you would have every reason to believe that as an important member of society, your contribution to  it  will be vital and having  an identity of its own. The society at large is eager to welcome the inspired social servants who bear insignia of this college of excellence.

Unfortunately, today, education is increasingly being seen as a way for students to increase their earning potential. We believe this development reflects a one-sided and incomplete understanding of the true purpose of education. The primary aim of education is to fostering the multi-dimensional personality equipped to face the challenges of practical life, cultivate the hidden qualities and potentialities in the students.

We are promoting the education which is based on technology and spirituality. Thus, the concepts of SIKHYA AND VIDYA being the two sides of education will sharpen the inner quality and will bring holistic development within the student. The main purpose of our education is to create Stalwarts, with strong character, Commitment, Courage, Compassion & Competence who not only will excel in all walks of his life but also will create equal opportunities for others through their discriminatory wisdom. In this process of imparting education, we are conducting seminar, lectures, yoga & meditation which helps the students to develop their personality and self-confidence.

We believe the ultimate goal of the life is to serve the society. This belief is truly the manifestation of a divine plan of the almighty. In true spirit we follow the footprint of the sage, saint, Pandit Shriram Sharma Acharya who throughout of his life believe in the concept of “The world will change, if we change ourselves”.

Whether or not you decide to apply for admission to GICM, allow us to say that if you can extract yourself from the attractions and illusions of the “earn and consume” mentality, it will be a step that bodes extremely well for both your future happiness and for the contributions to society that you will go on to make.

Please allow us to commend you for considering this path.""")

    st.write("<p style='text-align: left;'>Best Wishes<p>",unsafe_allow_html=True)
    
    st.write("<p style='text-align: left; color: #FF69B4; font-weight: bold, right ;'>Ashok Kumar Sahu</p>", unsafe_allow_html=True)
    st.write("<p style='text-align: left;  font-weight: bold, right ;'>Chairman</p>", unsafe_allow_html=True)
    st.write("<p style='text-align: left;'>Gayatri Institute of Computer & Management<p>",unsafe_allow_html=True)
    st.divider()


    
# --- CARRIER and PLACEMENT --- 


##############  Faculty ##############

elif page == "Faculty":
    st.title("Our Estimated Faculty")
    col1, col2 , col3 = st.columns(3)
    with col1:
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Faculty1.jpg", caption="Faculty1")
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Faculty2.jpg", caption="Faculty2")
    with col2:
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Faculty3.jpg", caption="Faculty3")
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Faculty4.jpg", caption="Faculty4")
    with col3:
        st.image("C:/Users/AMARESH/Desktop/AI/New folder/Faculty5.jpg", caption="Faculty5")

    
    

# --- CONTACT ---
elif page == "Contact":
    st.title("📞 Contact Us")
    st.write("📍 Vidyakunj,Rangunipalli,Via: Samarjhola, HINJILICUT,Ganjam,Odisha")
    st.write("📞 +91-94372 60429 ,+91-79786 97631")
    st.write("📧 gicm.odisha@gmail.com")
    st.map(data, zoom=14) # This shows a map (centered at 0,0 by default; you can pass coordinates)
# Apply the theme
apply_college_theme()

#--------------Chatbot Integration --------------

def college_chat():
    # Style the chat header
    st.markdown("### 🎓 GICM Assistant")
    #st.caption("Ask me about admissions, fees, or departments.")

    # 1. Initialize Chat History
    if "chat_history" not in st.session_state:
        st.session_state.chat_history = [
            {"role": "assistant", "content": "Welcome to GICM! How can I help you today?"}
        ]

    # 2. Container for messages (fixed height)
    chat_container = st.container(height=400)

    # 3. Display history
    with chat_container:
        for message in st.session_state.chat_history:
            with st.chat_message(message["role"]):
                st.markdown(message["content"])

    # 4. Chat Input
    if prompt := st.chat_input("Type your question here..."):
        # Add user message to history
        st.session_state.chat_history.append({"role": "user", "content": prompt})
        
        # Display user message immediately
        with chat_container:
            with st.chat_message("user"):
                st.markdown(prompt)

            # 5. Simple Logic for College FAQ
            with st.chat_message("assistant"):
                response = ""
                p = prompt.lower()
                if "good" in p or "morning" in p:
                    response = "Good morning User! Hope your day starts with good energy and good news. How are you feeling today?"

                elif "hi" in p or "hello" in p or "hey" in p:
                    response = "Hello! I'm the GICM Assistant. How can i help you today?"
                elif "yes" in p or "thank" in p:
                    response = "Aww nice 😄✨ glad to hear that! How can i help you Today"
                elif "question" in p or "query" in p or "ask" in p or "help" in p or "information" in p or "details" in p:
                    response = "Of course 😊. Ask me your questions-I'm listening"
                #elif ("bca" in p and "qualification" in p) :
                    #response = "Yes, we provide BCA program, The BCA program is a 3-year undergraduate course designed to provide students with a stront foundation in computer application and programming. It covers subjects like programming langauages, data stry=uctures, database management,and web development. To be eligiable for admission into the BCA program, candidates typically need to have completed the 10+2 or Diploma or ITI with a minimum percentage (usually around 50%) in any stream"    
                #elif ("ba" in p and "qualification" in p ):
                    #response = " Yes, we provide BA program,The BA Program is a 3-year undergraduate course that offers a wide range of subjects including Education, History, Political Science and Economics"
                elif "college" in p or "gicm" in p or "gayatri" in p:
                    response = "Ok! what do you want to know about GICM?"
                elif any(word in p for word in ["fine", "ok", "sure" , "alright" , "okay" ,"cool", "great", "awesome", "nice", "good", "well", "glad" ,"happy" , "good to hear" , "nice to hear"]):
                    response = "Great! How can I assist you further?"
                
                elif "admission" in p or "apply" in p or "enroll" in p or "join" in p or "admissions" in p or "applocation" in p:
                    response = "Admissions for 2026 are open! You can apply via the 'Admissions' tab above."
                elif "fee" in p or "cost" in p or "charges" in p:
                    response = "Tuition varies by department. kindly connect with administration for more details."
                elif "location" in p or "address" in p or "put up" in p or "putup" in p:
                    response = "Vidyakunj,Rangunipalli,Via: Samarjhola, HINJILICUT,Ganjam,Odisha."
                
                elif "department" in p or "course" in p:
                    response = "we offer BCA, B.Cs, BA, and B.com. Check the 'Departments' tab under Navigate for details!"
                elif ("bca" in p and "qualification" in p) :
                    response = "The BCA program is a 3-year undergraduate course designed to provide students with a stront foundation in computer application and programming. It covers subjects like programming langauages, data stry=uctures, database management,and web development. To be eligiable for admission into the BCA program, candidates typically need to have completed the 10+2 or Diploma or ITI with a minimum percentage (usually around 50%) in any stream"    
                elif ("ba" in p and "qualification" in p ):
                    response = " The BA Program is a 3-year undergraduate course that offers a wide range of subjects including Education, History, Political Science and Economics"
                elif "duration"   in p and "undergraduate" in p :
                    response = "Our undergraduate programs typically span 3 years, providing a comprehensive education in your chosen field."
                elif "contacts" in p or "phone" in p or "email" in p or "administration" in p:
                    response = "Kindly check the 'Contact' tab under Navigate for contact details."
                elif "hostel" in p  or "accommodation" in p:
                    response = "Yes, available."
                elif  "bam" in p or "berhampur" in p or "university" in p or "affiliated" in p:
                    response = "GICM is affiliated with Berhampur University."
                elif  "company" in p or "industry" in p or "placement" in p :
                    response = "Our students have been placed in various reputed companies across the IT and those are like TCS, Infosys, Wipro, Accenture and more. Kindly visit the Carrier and Placement tab and alumini tab for more details."
                else:
                    response = "I'm still learning! Would you like me to connect you with a human counselor?"
                
                st.markdown(response)
                st.session_state.chat_history.append({"role": "assistant", "content": response})

# --- Integration into your main app ---
with st.sidebar:
    college_chat()
    
    ########  e-lEARNING CHATBOT ##################
