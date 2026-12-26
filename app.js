
const pptxgen = window.PptxGenJS;

const form = document.getElementById("generatorForm");
const downloadBtn = document.getElementById("downloadBtn");

if (form) {
  form.addEventListener("submit", async function (event) {
    event.preventDefault();

    const topic = document.getElementById("topic")?.value?.trim();
    const slideCount = Number(
      document.getElementById("slideCount")?.value || 5
    );

    const theme = document.getElementById("theme")?.value || "blue";

    if (!topic) {
      alert("Masukkan topik presentasi terlebih dahulu.");
      return;
    }

    if (!window.PptxGenJS) {
      alert("Library PowerPoint belum berhasil dimuat.");
      return;
    }

    try {
      const pptx = new window.PptxGenJS();

      pptx.layout = "LAYOUT_WIDE";
      pptx.author = "AI PPTX Generator Pro";
      pptx.subject = topic;
      pptx.title = topic;
      pptx.company = "AI PPTX Generator Pro";

      const themes = {
        blue: "173B72",
        dark: "202938",
        green: "167C62"
      };

      const mainColor = themes[theme] || themes.blue;

      for (let i = 0; i < slideCount; i++) {
        const slide = pptx.addSlide();

        slide.background = { color: "F5F7FB" };

        slide.addShape(pptx.ShapeType.rect, {
          x: 0,
          y: 0,
          w: 13.333,
          h: 0.3,
          fill: { color: mainColor },
          line: { color: mainColor }
        });

        slide.addText(
          i === 0 ? topic : `${topic} - Bagian ${i + 1}`,
          {
            x: 0.7,
            y: 1.2,
            w: 11.8,
            h: 1.1,
            fontSize: 28,
            bold: true,
            color: mainColor,
            margin: 0.1,
            breakLine: false
          }
        );

        slide.addText(
          i === 0
            ? `Presentasi tentang ${topic}`
            : `Pembahasan ${topic} pada bagian ${i + 1}.`,
          {
            x: 0.8,
            y: 2.8,
            w: 11.5,
            h: 2,
            fontSize: 20,
            color: "333333",
            valign: "mid",
            margin: 0.15,
            breakLine: false
          }
        );

        slide.addText(`Slide ${i + 1}`, {
          x: 11.5,
          y: 6.9,
          w: 1,
          h: 0.3,
          fontSize: 10,
          color: "777777"
        });
      }

      await pptx.writeFile({
        fileName: `${topic.replace(/[^a-z0-9]/gi, "_")}.pptx`
      });

      alert("PowerPoint berhasil dibuat dan diunduh!");

    } catch (error) {
      console.error(error);
      alert("Gagal membuat PowerPoint: " + error.message);
    }
  });
}
