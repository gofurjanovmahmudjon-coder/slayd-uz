from io import BytesIO
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.util import Pt
import streamlit as st

st.title("📊 Talabalar uchun Slayd (PPTX) Yaratuvchi")
st.write("Mavzu va matnlarni kiriting — men tayyor PowerPoint taqdimotini yasab beraman!")

mavzu = st.text_input("Taqdimot mavzusi:", placeholder="Masalan: Sun'iy intellektning kelajagi")
muallif = st.text_input("Tayyorladi (F.I.Sh va guruh):", placeholder="Masalan: G'ofurjanov Mahmudjon, 214-guruh")

dizayn = st.selectbox(
    "Slayd dizayn rangini tanlang:",
    ["To'q ko'k (Rasmiy)", "Yashil (Zamonaviy)", "To'q qizil (Klassik)", "Qora (Minimalist)"]
)

ranglar = {
    "To'q ko'k (Rasmiy)": RGBColor(25, 55, 109),
    "Yashil (Zamonaviy)": RGBColor(20, 108, 67),
    "To'q qizil (Klassik)": RGBColor(139, 0, 0),
    "Qora (Minimalist)": RGBColor(33, 37, 41)
}
tanlangan_rang = ranglar[dizayn]

st.markdown("---")
slaydlar_soni = st.number_input("Nechta asosiy slayd qo'shmoqchisiz?", min_value=1, max_value=10, value=3)

slayd_malumotlari = []

for i in range(int(slaydlar_soni)):
    st.subheader(f"📄 {i+1}-slayd")
    sarlavha = st.text_input(f"{i+1}-slayd sarlavhasi (Reja):", key=f"title_{i}")
    matn = st.text_area(f"{i+1}-slayd matni (har bir fikrni yangi qatordan yozing):", key=f"text_{i}", height=100)
    slayd_malumotlari.append((sarlavha, matn))

st.markdown("---")

if st.button("🚀 Slaydni tayyorlash"):
    if mavzu:
        prs = Presentation()

        bosh_slayd = prs.slides.add_slide(prs.slide_layouts[0])
        title_shape = bosh_slayd.shapes.title
        subtitle_shape = bosh_slayd.placeholders[1]

        title_shape.text = mavzu
        title_shape.text_frame.paragraphs[0].font.color.rgb = tanlangan_rang
        title_shape.text_frame.paragraphs[0].font.bold = True

        subtitle_shape.text = f"Tayyorladi: {muallif}" if muallif else "Talaba taqdimoti"

        for sarlavha, matn in slayd_malumotlari:
            if sarlavha or matn:
                slayd = prs.slides.add_slide(prs.slide_layouts[1])
                s_title = slayd.shapes.title
                s_body = slayd.placeholders[1]

                s_title.text = sarlavha if sarlavha else "Asosiy qism"
                s_title.text_frame.paragraphs[0].font.color.rgb = tanlangan_rang
                s_title.text_frame.paragraphs[0].font.bold = True

                s_body.text = matn
                for p in s_body.text_frame.paragraphs:
                    p.font.size = Pt(20)

        yakun_slayd = prs.slides.add_slide(prs.slide_layouts[0])
        yakun_title = yakun_slayd.shapes.title
        yakun_title.text = "E'tiboringiz uchun rahmat!"
        yakun_title.text_frame.paragraphs[0].font.color.rgb = tanlangan_rang
        yakun_title.text_frame.paragraphs[0].font.bold = True

        buf = BytesIO()
        prs.save(buf)
        buf.seek(0)

        st.success("✅ Taqdimotingiz tayyor bo'ldi!")
        st.download_button(
            label="📥 PowerPoint faylni yuklab olish (.pptx)",
            data=buf,
            file_name="taqdimot.pptx",
            mime="application/vnd.openxmlformats-officedocument.presentationml.presentation"
        )
    else:
        st.warning("⚠️ Iltimos, kamida taqdimot mavzusini kiriting!")
