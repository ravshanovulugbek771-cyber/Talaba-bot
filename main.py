import telebot
import os
import google.generativeai as genai
from pptx import Presentation
from docx import Document
from telebot import types

# 1. Sozlamalar (Render-dagi Environment Variables-dan oladi)
TOKEN = os.environ.get('TELEGRAM_TOKEN')
GEMINI_KEY = os.environ.get('GEMINI_API_KEY')

bot = telebot.TeleBot(TOKEN)
genai.configure(api_key=GEMINI_KEY)
model = genai.GenerativeModel('gemini-pro')

# Foydalanuvchi tanlovlarini vaqtinchalik saqlash
user_states = {}

@bot.message_handler(commands=['start'])
def start(message):
    markup = types.ReplyKeyboardMarkup(row_width=2, resize_keyboard=True)
    btn1 = types.KeyboardButton("📊 Taqdimot (PPTX)")
    btn2 = types.KeyboardButton("📝 Referat (DOCX)")
    btn3 = types.KeyboardButton("🎓 Kurs ishi (DOCX)")
    markup.add(btn1, btn2, btn3)
    
    bot.send_message(
        message.chat.id, 
        "Assalomu alaykum! Men universal yordamchiman. 🤖\n\nNima tayyorlaymiz? Tanlang:", 
        reply_markup=markup
    )

@bot.message_handler(func=lambda message: message.text in ["📊 Taqdimot (PPTX)", "📝 Referat (DOCX)", "🎓 Kurs ishi (DOCX)"])
def handle_menu(message):
    user_states[message.chat.id] = {'type': message.text}
    bot.send_message(message.chat.id, "Mavzuni yuboring (masalan: 'Inson huquqlari' yoki 'AI kelajagi'):")

@bot.message_handler(func=lambda message: message.chat.id in user_states)
def process_request(message):
    topic = message.text
    u_type = user_states[message.chat.id]['type']
    
    waiting_msg = bot.send_message(message.chat.id, "⏳ AI ma'lumotlarni tahlil qilyapti, iltimos kuting...")
    
    try:
        if "Taqdimot" in u_type:
            file_path = generate_pptx(topic)
        else:
            file_path = generate_docx(topic, u_type)
            
        with open(file_path, 'rb') as f:
            bot.send_document(message.chat.id, f, caption=f"✅ {topic} mavzusidagi {u_type} tayyor!")
        
        os.remove(file_path) # Faylni yuborgach, serverdan o'chirish
        del user_states[message.chat.id]
        
    except Exception as e:
        bot.send_message(message.chat.id, "❌ Xatolik yuz berdi. API kalit yoki internet aloqasini tekshiring.")
        print(f"Error: {e}")

def generate_pptx(topic):
    prompt = f"'{topic}' mavzusida 6 ta slaydli taqdimot rejasi va matnini o'zbek tilida tayyorlang. Har bir slayd sarlavha va 3 ta punkt matndan iborat bo'lsin."
    response = model.generate_content(prompt)
    
    prs = Presentation()
    sections = response.text.split('\n\n')
    
    for i, section in enumerate(sections[:6]):
        slide_layout = prs.slide_layouts[1]
        slide = prs.slides.add_slide(slide_layout)
        slide.shapes.title.text = f"{topic} - {i+1}-slayd"
        slide.placeholders[1].text = section
        
    file_name = f"{topic}_taqdimot.pptx"
    prs.save(file_name)
    return file_name

def generate_docx(topic, doc_type):
    prompt = f"'{topic}' mavzusida mukammal {doc_type} matnini o'zbek tilida akademik uslubda yozing. Mundarija, kirish, asosiy qismlar va xulosa bo'lsin."
    response = model.generate_content(prompt)
    
    doc = Document()
    doc.add_heading(f"{topic} - {doc_type}", 0)
    doc.add_paragraph(response.text)
    
    file_name = f"{topic}_{doc_type.split()[0]}.docx"
    doc.save(file_name)
    return file_name

# Render uchun botni doimiy ochiq ushlab turish
print("Bot ishga tushdi...")
bot.infinity_polling()
