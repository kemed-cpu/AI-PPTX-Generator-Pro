
const form = document.getElementById("generatorForm");
const loading = document.getElementById("loading");
const result = document.getElementById("result");
const slideList = document.getElementById("slideList");
const generateBtn = document.getElementById("generateBtn");

let presentation = [];

const themes = {
  blue: { bg: "142B50", accent: "4385F5", text: "FFFFFF" },
  dark: { bg: "171923", accent: "A78BFA", text: "FFFFFF" },
  green: { bg: "153B35", accent: "36B98A", text: "FFFFFF" },
  purple: { bg: "35245A", accent: "AC83F5", text: "FFFFFF" }
};

function createSlides(topic, count, audience) {
  const titles = [
    "Pendahuluan",
    "Latar Belakang",
    "Konsep Utama",
    "Pembahasan",
    "Fakta dan Informasi",
    "Manfaat dan Peluang",
    "Tantangan",
    "Strategi Pengembangan",
    "Kesimpulan",
    "Penutup"
  ];

  const descriptions = [
    `Memperkenalkan topik ${topic} dan ruang lingkup pembahasan.`,
    `Menguraikan latar belakang, alasan, dan pentingnya memahami ${topic}.`,
    `Menjelaskan konsep dasar dan istilah penting terkait ${topic}.`,
    `Membahas aspek utama dan penerapan ${topic} secara sistematis.`,
    `Mengidentifikasi informasi, contoh, dan data yang relevan.`,
    `Menjelaskan manfaat serta peluang pengembangan di masa depan.`,
    `Mengidentifikasi hambatan dan risiko yang perlu diperhatikan.`,
    `Menyusun langkah strategis untuk pengembangan dan penerapan.`,
    `Merangkum poin penting dan hasil pembahasan.`,
    `Menyampaikan pesan akhir dan ajakan untuk bertindak.`
  ];

  const slides = [];

  for (let i = 0; i < count; i++) {
    const index = i % titles.length;

    slides.push({
      title: i === 0 ? topic : titles[index],
      body: i === 0
        ? `Presentasi mengenai ${topic}\nTarget audiens: ${audience}`
        : descriptions[index],
      points: [
        `Memahami aspek penting ${topic}`,
        `Mengenali penerapan dalam kehidupan nyata`,
        `Menyusun langkah dan rekomendasi`
      ]
    });
  }

  return slides;
}

form.addEventListener("submit", function(event) {
  event.preventDefault();

  const topic = document.getElementById("topic").value.trim();
  const count = Number(document.getElementById("slideCount").value);
  const audience = document.getElementById("audience").value;

  if (!topic) {
    alert("Silakan masukkan topik presentasi.");
    return;
  }

  generateBtn.disabled = true;
  loading.classList.remove("hidden");
  result.classList.add("hidden");

  setTimeout(() => {
    presentation = createSlides(topic, count, audience);

    slideList.innerHTML = "";

    presentation.forEach((slide, index) => {
      const item = document.createElement("div");
      item.className = "slide-item";

      const number = document.createElement("div");
      number.className = "slide-number";
      number.textContent = String(index + 1).padStart(2, "0");

      const content = document.createElement("div");
      const heading = document.createElement("h3");
      const description = document.createElement("p");

      heading.textContent = slide.title;
      description.textContent = slide.body;

      content.append(heading, description);
      item.append(number, content);
      slideList.appendChild(item);
    });

    document.getElementById("resultInfo").textContent =
      `${topic} • ${count} slide • ${audience}`;

    loading.classList.add("hidden");
    result.classList.remove("hidden");
    generateBtn.disabled = false;

    result.scrollIntoView({ behavior: "smooth" });
  }, 700);
});

document.getElementById("downloadBtn").addEventListener("click", async function() {
  if (!presentation.length) {
    alert("Buat presentasi terlebih dahulu.");
    return;
  }

  if (typeof pptxgen === "undefined") {
    alert("Library PowerPoint belum berhasil dimuat. Periksa koneksi internet.");
    return;
  }

  const themeName = document.getElementById("theme").value;
  const theme = themes[themeName];
  const topic = document.getElementById("topic").value.trim();

  const pptx = new pptxgen();
  pptx.layout = "LAYOUT_WIDE";
  pptx.author = "AI PPTX Generator Pro";
  pptx.subject = topic;
  pptx.title = topic;
  pptx.company = "AI PPTX Generator Pro";
  pptx.lang = "id-ID";

  presentation.forEach((item, index) => {
    const slide = pptx.addSlide();

    slide.background = { color: theme.bg };

    slide.addShape(pptx.ShapeType.rect, {
      x: 0, y: 0, w: 0.18, h: 7.5,
      fill: { color: theme.accent },
      line: { color: theme.accent }
    });

    slide.addText(item.title, {
      x: 0.7, y: 0.7, w: 11.5, h: 1.1,
      fontFace: "Aptos Display",
      fontSize: index === 0 ? 30 : 27,
      bold: true,
      color: theme.text,
      breakLine: false,
      valign: "mid",
      margin: 0
    });

    slide.addShape(pptx.ShapeType.line, {
      x: 0.7, y: 2.0, w: 2.0, h: 0,
      line: { color: theme.accent, width: 3 }
    });

    slide.addText(item.body, {
      x: 0.8, y: 2.5, w: 10.8, h: 1.1,
      fontSize: 18,
      color: "E4E9F5",
      breakLine: false,
      valign: "mid",
      margin: 0.08,
      fit: "shrink"
    });

    if (index !== 0) {
      slide.addText(item.points.map(p => "• " + p).join("\n"), {
        x: 1.0, y: 4.0, w: 10.5, h: 2.0,
        fontSize: 17,
        color: theme.text,
        breakLine: false,
        valign: "top",
        lineSpacingMultiple: 1.2,
        margin: 0.1,
        fit: "shrink"
      });
    }

    slide.addText(
      `AI PPTX Generator Pro  |  ${index + 1} / ${presentation.length}`,
      {
        x: 0.8, y: 7.05, w: 11, h: 0.2,
        fontSize: 9,
        color: "AAB5CC",
        margin: 0
      }
    );
  });

  const button = this;
  button.disabled = true;
  button.textContent = "Menyiapkan PowerPoint...";

  try {
    const filename = topic
      .replace(/[^a-z0-9]/gi, "-")
      .replace(/-+/g, "-")
      .replace(/^-|-$/g, "")
      .slice(0, 45) || "presentasi";

    await pptx.writeFile({
      fileName: `${filename}.pptx`
    });

    button.textContent = "✓ PowerPoint Berhasil Diunduh";
  } catch (error) {
    console.error(error);
    alert("Gagal membuat PowerPoint. Silakan coba lagi.");
    button.textContent = "↓ Unduh PowerPoint (.pptx)";
  } finally {
    button.disabled = false;
  }
});
