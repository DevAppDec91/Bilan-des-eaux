/* Lecture des rapports d'analyses du LASE (capacités) : texte du PDF (pdf.js), à défaut reconnaissance optique
   (tesseract.js, langue française intégrée). Tout est lu sur ce poste, rien n'est envoyé. Repris de Saisie_bilan_des_eaux.html. */
'use strict';
const Lase = {
  _scripts: {},
  charger(src) {
    if (this._scripts[src]) return this._scripts[src];
    return (this._scripts[src] = new Promise((ok, ko) => { const s = document.createElement('script'); s.src = src; s.onload = ok; s.onerror = () => ko(new Error('module introuvable : ' + src)); document.head.appendChild(s); }));
  },
  async pdfjs() {
    await this.charger('vendor/pdf.min.js');
    if (!this._pdfw) {
      const code = await (await fetch('vendor/pdf.worker.min.js')).text();
      this._pdfw = URL.createObjectURL(new Blob([code], { type: 'text/javascript' }));
      window.pdfjsLib.GlobalWorkerOptions.workerSrc = this._pdfw;
    }
    return window.pdfjsLib;
  },
  /* texte du PDF reconstitué ligne par ligne (éléments regroupés par ordonnée, triés de gauche à droite) */
  async textePdf(buf) {
    const pdfjsLib = await this.pdfjs();
    const doc = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
    const pages = [];
    for (let n = 1; n <= doc.numPages; n++) {
      const tc = await (await doc.getPage(n)).getTextContent();
      const lignes = [];
      for (const it of tc.items) {
        if (!it.str || !it.str.trim()) continue;
        const y = it.transform[5], x = it.transform[4];
        let l = lignes.find(q => Math.abs(q.y - y) < Math.max(2, (it.height || 8) * 0.45));
        if (!l) { l = { y, items: [] }; lignes.push(l); }
        l.items.push({ x, s: it.str });
      }
      lignes.sort((a, b) => b.y - a.y);
      pages.push(lignes.map(l => l.items.sort((a, b) => a.x - b.x).map(i => i.s).join(' ')).join('\n'));
    }
    return pages.join('\n');
  },
  async ocrPdf(buf, progres) {
    const pdfjsLib = await this.pdfjs();
    if (!this._ocr) {
      progres('préparation de la reconnaissance optique…');
      await this.charger('vendor/tesseract.min.js');
      const [core, worker, fra] = await Promise.all([fetch('vendor/tesseract-core.js').then(r => r.text()), fetch('vendor/tesseract-worker.js').then(r => r.text()), fetch('vendor/fra.traineddata.gz').then(r => r.arrayBuffer())]);
      const b = new Uint8Array(fra); let bin = ''; for (let i = 0; i < b.length; i += 32768) bin += String.fromCharCode.apply(null, b.subarray(i, i + 32768));
      // données de langue servies au moteur par une fonction fetch locale (aucun accès réseau)
      const prefixe = 'self.__fra=' + JSON.stringify(btoa(bin)) + ';' +
        "var __f=self.fetch;self.fetch=function(u){if(String(u).indexOf('traineddata')<0)return __f.apply(self,arguments);" +
        'var b=atob(self.__fra),a=new Uint8Array(b.length);for(var i=0;i<b.length;i++)a[i]=b.charCodeAt(i);' +
        'return Promise.resolve(new Response(a,{status:200}));};\n';
      this._ocr = await window.Tesseract.createWorker('fra', 1, {
        workerPath: URL.createObjectURL(new Blob([prefixe, core, '\n;\n', worker], { type: 'text/javascript' })),
        langPath: 'https://local.invalid', workerBlobURL: false, corePath: 'integre.js', cacheMethod: 'none', gzip: true
      });
    }
    const doc = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
    const textes = [];
    for (let n = 1; n <= doc.numPages; n++) {
      progres(`reconnaissance optique, page ${n} / ${doc.numPages}…`);
      const page = await doc.getPage(n), vp = page.getViewport({ scale: 2.5 });
      const cv = document.createElement('canvas'); cv.width = vp.width; cv.height = vp.height;
      const ctx = cv.getContext('2d'); ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, cv.width, cv.height);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;
      textes.push((await this._ocr.recognize(cv)).data.text);
    }
    return textes.join('\n');
  },
  /* fichier (PDF, .txt, .md) → { rapport, vals:[{ cle, nom, mois, annee, gbq, inf }], ocr } */
  async lire(fichier, progres = () => {}) {
    if (/\.pdf$/i.test(fichier.name) || fichier.type === 'application/pdf') {
      const octets = new Uint8Array(await fichier.arrayBuffer());
      const t = await this.textePdf(octets.slice());
      const r = Eaux.analyserLase(t, fichier.name);
      if (r.vals.length) return r;
      const t2 = await this.ocrPdf(octets.slice(), progres);   // polices sans table Unicode ou document scanné
      return Object.assign(Eaux.analyserLase(t2, fichier.name), { ocr: true });
    }
    return Eaux.analyserLase(await fichier.text(), fichier.name);
  }
};
