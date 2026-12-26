
"use strict";

document.addEventListener("DOMContentLoaded", function () {

  const form = document.getElementById("generatorForm");
  const topicInput = document.getElementById("topic");
  const countInput = document.getElementById("slideCount");
  const themeInput = document.getElementById("theme");
  const audienceInput = document.getElementById("audience");

  const loading = document.getElementById("loading");
  const result = document.getElementById("result");
  const slideList = document.getElementById("slideList");
  const resultInfo = document.getElementById("resultInfo");
  const generateBtn = document.getElementById("generateBtn");
  const downloadBtn = document.getElementById("downloadBtn");
  const errorMessage = document.getElementById("errorMessage");

  let presentation = [];
  let currentTopic = "";

  const themeColors = {
    blue: {
      background: "142B50",
      accent: "4385F5",
      text: "FFFFFF"
    },
    dark: {
      background: "171923",
      accent: "A78BFA",
      text: "FFFFFF"
    },
    green: {
      background: "153B35",
      accent: "36B98A",
      text: "FFFFFF"
    },
    purple: {
      background: "35245A",
      accent: "AC83F5",
      text: "FFFFFF"
    }
  };

  function makeSlides(topic, count, audience) {

    const sections = [
      "Pendahuluan",
      "Latar Belakang",
      "Pengertian dan Konsep Dasar",
      "Pembahasan Utama",
      "Fakta dan Informasi",
      "Manfaat dan Peluang",
      "Tantangan dan Hambatan",
      "Strategi dan Solusi",
      "Kesimpulan",
      "Penutup"
    ];

    const descriptions = [
      `Memperkenalkan topik ${topic} dan tujuan presentasi.`,
      `Menjelaskan latar belakang dan alasan pentingnya membahas ${topic}.`,
      `Menguraikan pengertian, konsep dasar, dan istilah penting.`,
      `Membahas aspek utama yang berkaitan dengan ${topic}.`,
      `Menyajikan informasi dan contoh yang relevan.`,
      `Mengidentifikasi manfaat serta peluang pengembangan.`,
      `Menjelaskan tantangan yang perlu diperhatikan.`,
      `Menguraikan strategi dan solusi yang dapat diterapkan.`,
      `Merangkum seluruh pembahasan dan poin penting.`,
      `Menyampaikan pesan akhir kepada audiens.`
    ];

    const slides = [];

    for (let i = 0; i < count; i++) {

      const sectionIndex = i % sections.length;

      slides.push({
        title: i === 0 ? topic : sections[sectionIndex],
        body: i === 0
          ? `Presentasi mengenai ${topic}.`
          : descriptions[sectionIndex],
        points: [
          `Memahami konsep ${topic}.`,
          `Mengetahui penerapan dan manfaatnya.`,
          `Mengidentifikasi tantangan dan solusi.`
        ],
        audience: audience
      });
    }

    return slides;
  }

  function showError(message) {
    errorMessage.textContent = message;
    errorMessage.classList.remove("hidden");
  }

  function renderSlides(slides) {

    slideList.innerHTML = "";

    slides.forEach((slide, index) => {

      const item = document.createElement("div");
      item.className = "slide-item";

      const number = document.createElement("div");
      number.className = "slide-number";
      number.textContent = String(index + 1).padStart(2, "0");

      const content = document.createElement("div");

      const heading = document.createElement("h3");
      heading.textContent = slide.title;

      const description = document.createElement("p");
      description.textContent = slide.body;

      content.appendChild(heading);
      content.appendChild(description);

      item.appendChild(number);
      item.appendChild(content);

      slideList.appendChild(item);
    });
  }

  // LANGSUNG MEMBUAT PRESENTASI, TANPA MENU RISET
  form.addEventListener("submit", function (event) {

    event.preventDefault();
    event.stopPropagation();

    const topic = topicInput.value.trim();
    const count = Number(countInput.value);
    const audience = audienceInput.value;

    errorMessage.classList.add("hidden");

    if (!topic) {
      showError("Masukkan topik presentasi terlebih dahulu.");
      return;
    }

    if (!Number.isInteger(count) || count < 1 || count > 20) {
      showError("Jumlah slide tidak valid.");
      return;
    }

    generateBtn.disabled = true;
    loading.classList.remove("hidden");
    result.classList.add("hidden");

    setTimeout(function () {

      try {

        presentation = makeSlides(topic, count, audience);
        currentTopic = topic;

        renderSlides(presentation);

        resultInfo.textContent =
          topic + " | " + count + " Slide | " + audience;

        loading.classList.add("hidden");
        result.classList.remove("hidden");
        generateBtn.disabled = false;

        result.scrollIntoView({
          behavior: "smooth",
          block: "start"
        });

      } catch (error) {

        loading.classList.add("hidden");
        generateBtn.disabled = false;

        showError("Gagal membuat presentasi: " + error.message);

      }

    }, 500);

  });

  // MEMBUAT FILE POWERPOINT
  downloadBtn.addEventListener("click", async function () {

    if (!presentation.length) {
      showError("Buat presentasi terlebih dahulu.");
      return;
    }

    // Mendukung nama global library PptxGenJS
    const PptxConstructor =
      window.pptxgen || window.PptxGenJS;

    if (typeof PptxConstructor !== "function") {
      showError(
        "Library PowerPoint belum dimuat. Periksa koneksi internet dan muat ulang halaman."
      );
      return;
    }

    const selectedTheme =
      themeColors[themeInput.value] || themeColors.blue;

    const pptx = new PptxConstructor();

    pptx.layout = "LAYOUT_WIDE";
    pptx.author = "AI PPTX Generator Pro";
    pptx.subject = currentTopic;
    pptx.title = currentTopic;
    pptx.company = "AI PPTX Generator Pro";
    pptx.lang = "id-ID";

    presentation.forEach(function (item, index) {

      const slide = pptx.addSlide();

      slide.background = {
        color: selectedTheme.background
      };

      slide.addShape(pptx.ShapeType.rect, {
        x: 0,
        y: 0,
        w: 0.18,
        h: 7.5,
        fill: {
          color: selectedTheme.accent
        },
        line: {
          color: selectedTheme.accent
        }
      });

      slide.addText(item.title, {
        x: 0.7,
        y: 0.7,
        w: 11.5,
        h: 1.2,
        fontFace: "Aptos Display",
        fontSize: index === 0 ? 30 : 27,
        bold: true,
        color: selectedTheme.text,
        margin: 0.1,
        breakLine: false,
        fit: "shrink"
      });

      slide.addShape(pptx.ShapeType.line, {
        x: 0.7,
        y: 2.1,
        w: 2.0,
        h: 0,
        line: {
          color: selectedTheme.accent,
          width: 3
        }
      });

      slide.addText(item.body, {
        x: 0.8,
        y: 2.6,
        w: 10.8,
        h: 1.0,
        fontSize: 19,
        color: "E4E9F5",
        margin: 0.1,
        breakLine: false,
        fit: "shrink"
      });

      if (index !== 0) {

        const bulletText = item.points
          .map(point => "• " + point)
          .join("\n");

        slide.addText(bulletText, {
          x: 1.0,
          y: 4.0,
          w: 10.5,
          h: 2.0,
          fontSize: 17,
          color: selectedTheme.text,
          valign: "top",
          margin: 0.1,
          breakLine: false,
          fit: "shrink"
        });

      }

      slide.addText(
        "AI PPTX Generator Pro | " +
        (index + 1) + " / " + presentation.length,
        {
          x: 0.8,
          y: 7.05,
          w: 11,
          h: 0.2,
          fontSize: 9,
          color: "AAB5CC",
          margin: 0
        }
      );

    });

    downloadBtn.disabled = true;
    downloadBtn.textContent = "Menyiapkan PowerPoint...";

    try {

      const safeName = currentTopic
        .replace(/[^a-z0-9]/gi, "-")
        .replace(/-+/g, "-")
        .replace(/^-|-$/g, "")
        .slice(0, 50) || "presentasi";

      await pptx.writeFile({
        fileName: safeName + ".pptx"
      });

      downloadBtn.textContent = "✓ Berhasil Diunduh";

    } catch (error) {

      console.error("PowerPoint error:", error);

      showError(
        "Gagal membuat file PowerPoint. " + error.message
      );

      downloadBtn.textContent =
        "↓ UNDUH POWERPOINT (.PPTX)";

    } finally {

      downloadBtn.disabled = false;

    }

  });

});
