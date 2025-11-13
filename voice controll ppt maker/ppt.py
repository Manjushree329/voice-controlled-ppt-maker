import speech_recognition as sr
from pptx import Presentation
from pptx.util import Pt, Inches
from pptx.enum.text import PP_ALIGN
from pptx.dml.color import RGBColor
import pyttsx3
import wikipedia
import os
import re

# Initialize TTS engine
engine = pyttsx3.init()

def speak(text):
    print(f"System: {text}")
    engine.say(text)
    engine.runAndWait()

def listen_for_input(prompt_text):
    recognizer = sr.Recognizer()
    speak(prompt_text)
    with sr.Microphone() as source:
        print("\nListening...")
        recognizer.adjust_for_ambient_noise(source, duration=3)
        try:
            audio = recognizer.listen(source, timeout=10, phrase_time_limit=15)
            print("Processing your voice input...")
            text = recognizer.recognize_google(audio)
            print(f"✓ You said: '{text}'")
            return text
        except sr.WaitTimeoutError:
            speak("No speech detected. Please try again.")
            return None
        except sr.UnknownValueError:
            speak("Could not understand audio. Please speak clearly.")
            return None
        except sr.RequestError as e:
            speak("Error with speech recognition service.")
            print(f"Error: {e}")
            return None

def get_topic():
    speak("Welcome to the Voice Controlled PowerPoint Generator!")
    topic = listen_for_input("Please tell me the topic of your presentation.")
    if topic:
        speak(f"Great! Your topic is {topic}")
        return topic
    return None

def extract_number(text):
    if not text:
        return None

    text = text.lower().replace('-', ' ').replace('_', ' ')
    
    # Map words to numbers, including common mishears
    number_map = {
        'zero':0, 'one':1, 'two':2, 'three':3, 'four':4, 'for':4, 'five':5,
        'six':6, 'seven':7, 'eight':8, 'nine':9, 'ten':10,
        'eleven':11, 'twelve':12, 'thirteen':13, 'fourteen':14, 'fifteen':15,
        'sixteen':16, 'seventeen':17, 'eighteen':18, 'nineteen':19, 'twenty':20,
        'a':1, 'an':1, 'single':1, 'couple':2, 'few':3, 'several':5, 'dozen':12
    }

    # Try word mapping first
    for word in text.split():
        if word in number_map:
            return number_map[word]
    
    # Try digits
    digits = re.findall(r'\d+', text)
    if digits:
        return int(digits[0])
    
    return None

def get_slide_count():
    max_attempts = 3
    for attempt in range(max_attempts):
        if attempt == 0:
            response = listen_for_input("How many slides do you need? Say a number or digit.")
        else:
            response = listen_for_input(f"Please repeat clearly. Attempt {attempt + 1} of {max_attempts}.")
        
        if not response:
            continue
        
        slide_count = extract_number(response)
        print(f"DEBUG: extracted slide count: {slide_count}")
        
        if slide_count is None:
            speak(f"I couldn't find a number in what you said: {response}")
            continue
        if not (1 <= slide_count <= 50):
            speak(f"I heard {slide_count}. Please choose between 1 and 50 slides.")
            continue
        
        speak(f"Perfect! I will create {slide_count} slides for you.")
        return slide_count

    # Fallback to typing
    speak("Let's type the number instead.")
    try:
        typed_count = input("Please TYPE the number of slides (1-50): ")
        slide_count = int(typed_count)
        if 1 <= slide_count <= 50:
            speak(f"Thank you! I will create {slide_count} slides.")
            return slide_count
        else:
            speak("Number out of range.")
            return None
    except:
        speak("Invalid input.")
        return None

def fetch_wikipedia_content(topic, num_slides):
    speak(f"Searching Wikipedia for information about {topic}")
    try:
        search_results = wikipedia.search(topic, results=3)
        if not search_results:
            speak("Could not find information. Using generic content.")
            return None
        page = wikipedia.page(search_results[0], auto_suggest=False)
        content = page.content
        sections = [re.sub(r'\s+', ' ', s) for s in content.split('\n\n') if s.strip() and len(s) > 100]
        return {'title': page.title, 'summary': page.summary, 'sections': sections}
    except wikipedia.exceptions.DisambiguationError as e:
        page = wikipedia.page(e.options[0])
        return {'title': page.title, 'summary': page.summary, 'sections': page.content.split('\n\n')}
    except Exception as e:
        print(f"Error fetching Wikipedia: {e}")
        speak("Error fetching Wikipedia content.")
        return None

def extract_words(text, word_count=50):
    words = text.split()
    if len(words) <= word_count:
        return text
    extracted = ' '.join(words[:word_count])
    if not extracted.endswith(('.', '!', '?')):
        remaining = ' '.join(words[word_count:])
        sentence_end = re.search(r'[.!?]', remaining)
        if sentence_end:
            extracted += remaining[:sentence_end.end()]
    return extracted.strip()

def create_presentation(num_slides, topic, wiki_data, output_path):
    try:
        speak("Creating your presentation. Please wait...")
        prs = Presentation()
        prs.slide_width = Inches(10)
        prs.slide_height = Inches(7.5)
        for i in range(1, num_slides + 1):
            slide = prs.slides.add_slide(prs.slide_layouts[6])
            if wiki_data:
                if i == 1:
                    slide_title = wiki_data['title'].upper()
                    slide_content = extract_words(wiki_data['summary'], 50)
                else:
                    section_index = (i - 2) % len(wiki_data['sections'])
                    slide_title = f"{wiki_data['title'].upper()} - PART {i}"
                    slide_content = extract_words(wiki_data['sections'][section_index], 50)
            else:
                slide_title = topic.upper()
                slide_content = f"This slide {i} of {num_slides} contains information about {topic}."
            # Title box
            title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1))
            title_frame = title_box.text_frame
            title_frame.word_wrap = True
            p = title_frame.paragraphs[0]
            p.text = slide_title
            p.font.name = 'Times New Roman'
            p.font.size = Pt(32)
            p.font.bold = True
            p.font.color.rgb = RGBColor(0, 0, 0)
            p.alignment = PP_ALIGN.CENTER
            # Content box
            content_box = slide.shapes.add_textbox(Inches(0.5), Inches(2), Inches(9), Inches(5))
            content_frame = content_box.text_frame
            content_frame.word_wrap = True
            p = content_frame.paragraphs[0]
            p.text = slide_content
            p.font.name = 'Times New Roman'
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(0, 0, 0)
            p.space_after = Pt(12)
            p.alignment = PP_ALIGN.LEFT
            # Slide number
            slide_num_box = slide.shapes.add_textbox(Inches(9), Inches(7), Inches(0.5), Inches(0.3))
            slide_num_frame = slide_num_box.text_frame
            p = slide_num_frame.paragraphs[0]
            p.text = str(i)
            p.font.size = Pt(12)
            p.font.color.rgb = RGBColor(128, 128, 128)
            print(f"Created slide {i}/{num_slides}")
        prs.save(output_path)
        speak(f"Presentation ready! {num_slides} slides created.")
        print(f"Saved: {output_path}")
        return True
    except Exception as e:
        speak("Error creating presentation.")
        print(f"Error: {e}")
        import traceback
        traceback.print_exc()
        return False

def main():
    # Output folder
    output_folder = r"C:\Users\MANJUSHREE\Desktop\voice controll ppt maker"
    if not os.path.exists(output_folder):
        os.makedirs(output_folder)

    # Get topic via voice
    topic = get_topic()
    if not topic:
        speak("Failed to get topic. Exiting.")
        return

    # Get slide count via voice
    slide_count = get_slide_count()
    if not slide_count:
        speak("Failed to get slide count. Exiting.")
        return

    # Fetch Wikipedia content
    wiki_data = fetch_wikipedia_content(topic, slide_count)

    # Output path
    safe_topic = "".join(c for c in topic if c.isalnum() or c in (' ', '_')).rstrip().replace(' ', '_')
    output_path = os.path.join(output_folder, f"{safe_topic}_presentation.pptx")

    # Create presentation
    speak("Now creating your presentation. This may take a moment.")
    create_presentation(slide_count, topic, wiki_data, output_path)

    speak("Thank you for using the Voice Controlled PowerPoint Generator. Goodbye!")

if __name__ == "__main__":
    main()
