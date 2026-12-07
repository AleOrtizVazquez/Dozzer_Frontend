// Lo que comparten las páginas sin usuario: pedir.html (QR) y firmar.html (enlace de validación)
(function () {
  const host = location.hostname;
  const local = host === 'localhost' || /^(127\.|10\.|192\.168\.|172\.(1[6-9]|2\d|3[01])\.)/.test(host);
  const API = (local ? location.protocol + '//' + host + ':8080/api' : 'https://dozzer-api.onrender.com/api') + '/publico';

  async function api(ruta, cuerpo) {
    let r;
    try {
      r = await fetch(API + ruta, cuerpo ? { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(cuerpo) } : {});
    } catch (e) {
      throw new Error('No hay conexión con DOZZER. Revisa tu internet e inténtalo otra vez.');
    }
    const d = await r.json().catch(() => ({}));
    if (!r.ok) { const e = new Error(d.error || 'No se pudo completar. Inténtalo otra vez.'); e.estado = r.status; throw e; }
    return d;
  }

  const esc = t => String(t == null ? '' : t).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const $ = id => document.getElementById(id);

  function fecha(f) {
    const d = new Date(String(f || '').slice(0, 10) + 'T00:00:00');
    return isNaN(d) ? '' : d.toLocaleDateString('es-MX', { day: 'numeric', month: 'long', year: 'numeric' });
  }

  function leerImagen(archivo) {
    return new Promise((ok, mal) => {
      const url = URL.createObjectURL(archivo), i = new Image();
      i.onload = () => { URL.revokeObjectURL(url); ok(i); };
      i.onerror = () => { URL.revokeObjectURL(url); mal(new Error('No se pudo leer la imagen')); };
      i.src = url;
    });
  }

  // Recuadro para firmar con el dedo; también acepta una imagen de la firma
  function firma(contenedor, conArchivo) {
    contenedor.innerHTML = '<div class="pad"><canvas width="600" height="220" aria-label="Recuadro para firmar"></canvas><span>Firma aquí con el dedo</span><button type="button">Borrar</button></div>'
      + (conArchivo ? '<label class="subir">O sube una foto de tu firma en hoja blanca<input type="file" accept="image/*" hidden></label>' : '');
    const c = contenedor.querySelector('canvas'), x = c.getContext('2d', { willReadFrequently: true }), guia = contenedor.querySelector('span');
    let antes = null, hay = false;
    const punto = e => { const r = c.getBoundingClientRect(); return [(e.clientX - r.left) * c.width / r.width, (e.clientY - r.top) * c.height / r.height]; };
    const marcar = v => { hay = v; guia.hidden = v; };
    x.lineWidth = 5; x.lineCap = x.lineJoin = 'round'; x.strokeStyle = '#14243a';
    c.addEventListener('pointerdown', e => { e.preventDefault(); try { c.setPointerCapture(e.pointerId); } catch (_) { /* */ } antes = punto(e); });
    c.addEventListener('pointermove', e => {
      if (!antes) return;
      const p = punto(e);
      x.beginPath(); x.moveTo(antes[0], antes[1]); x.lineTo(p[0], p[1]); x.stroke();
      antes = p; marcar(true);
    });
    ['pointerup', 'pointercancel'].forEach(t => c.addEventListener(t, () => { antes = null; }));
    const borrar = () => { x.clearRect(0, 0, c.width, c.height); marcar(false); };
    contenedor.querySelector('button').onclick = borrar;
    const archivo = contenedor.querySelector('input');
    if (archivo) archivo.onchange = async () => {
      if (!archivo.files[0]) return;
      try {
        const i = await leerImagen(archivo.files[0]), k = Math.min(c.width / i.width, c.height / i.height);
        borrar();
        x.drawImage(i, (c.width - i.width * k) / 2, (c.height - i.height * k) / 2, i.width * k, i.height * k);
        // El papel se vuelve transparente y la tinta, oscura
        const d = x.getImageData(0, 0, c.width, c.height);
        for (let n = 0; n < d.data.length; n += 4) {
          const luz = (d.data[n] + d.data[n + 1] + d.data[n + 2]) / 3;
          d.data[n + 3] = d.data[n + 3] && luz < 135 ? 255 : 0;
          d.data[n] = 20; d.data[n + 1] = 36; d.data[n + 2] = 58;
        }
        x.putImageData(d, 0, 0);
        marcar(d.data.some((v, n) => n % 4 === 3 && v > 0));
      } catch (e) { alert(e.message); }
      archivo.value = '';
    };
    return { valor: () => hay ? c.toDataURL('image/png') : '' };
  }

  window.DZ = { api, esc, $, fecha, leerImagen, firma };
})();
