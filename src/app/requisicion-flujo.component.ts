import { Component, EventEmitter, Input, OnChanges, OnInit, Output, SimpleChanges } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { HttpClient } from '@angular/common/http';
import { firstValueFrom } from 'rxjs';
import * as QRCode from 'qrcode';
import { API_URL } from './config';

// Requisiciones con validación: revisor -> jefe de proyecto -> dirección -> compras e inventario
export const ESTADOS_FLUJO: Record<string, string> = {
  POR_REVISAR: 'Por revisar', EN_JEFE: 'Firma del jefe', EN_DIRECCION: 'Firma de Dirección', EN_COMPRAS: 'Falta costo',
  CONSULTA_STOCK: '¿Hay existencia?', POR_COMPRAR: 'Por comprar', COMPRADA: 'Comprada', SURTIDA: 'Surtida', RECIBIDA: 'Recibida'
};
export const FLUJO_TERMINADO = ['SURTIDA', 'RECIBIDA', 'RECHAZADA', 'CANCELADA'];
export const FLUJO_VALIDADO = ['EN_COMPRAS', 'CONSULTA_STOCK', 'POR_COMPRAR', 'COMPRADA', 'SURTIDA', 'RECIBIDA'];

const ESTILOS = `
  :host{display:block}
  button{font:inherit;cursor:pointer}
  button:disabled{opacity:.55;cursor:default}
  label{margin:0 0 10px}
  input,select,textarea{margin-top:5px}
  .caja{border:1.5px solid #e3e9f1;border-radius:14px;padding:14px;margin-bottom:14px;background:#fff}
  .caja.toca{border-color:#f0c98a;background:#fffdf8}
  h3{font-size:15px;margin:0 0 10px;color:#14243a}
  p{margin:0 0 10px;font-size:14px;color:#41546b}
  .b{border:0;border-radius:11px;background:#244c78;color:#fff;font-weight:700;font-size:14px;padding:11px 16px}
  .b.claro{background:#fff;color:#244c78;border:1.5px solid #b9cbe0}
  .b.rojo{background:#fff;color:#b23c45;border:1.5px solid #e6b9bd}
  .b.wa{background:#1d7a4f;text-decoration:none}
  .fila{display:flex;gap:8px;flex-wrap:wrap;align-items:center}
  .dos{display:grid;grid-template-columns:1fr 1fr;gap:0 10px}
  .err{background:#fdecee;color:#9b2c35;border-radius:10px;padding:10px 12px;font-size:14px;font-weight:600}
  .aviso{background:#fff4dc;color:#7a4a08;border-radius:10px;padding:10px 12px;font-size:14px}
  .item{border:1px solid #e3e9f1;border-radius:11px;padding:10px;margin-bottom:8px}
  @media(max-width:600px){.dos{grid-template-columns:1fr}}
`;

function mensaje(e: any): string {
  return e?.error?.error || (e?.status === 0 ? 'No hay conexión con el servidor.' : 'No se pudo completar. Inténtalo otra vez.');
}

// Abre WhatsApp con el mensaje escrito; quien lo envía elige el contacto
function enlaceWhatsapp(texto: string): string { return 'https://wa.me/?text=' + encodeURIComponent(texto); }

async function copiar(t: string): Promise<boolean> {
  try { await navigator.clipboard.writeText(t); return true; } catch { return false; }
}

// Lo que le toca hacer a cada quien, dentro del detalle de la requisición
@Component({
  selector: 'dz-rq-pasos',
  standalone: true,
  imports: [CommonModule, FormsModule],
  template: `
  <div class="caja" *ngIf="d.motivo || d.proyecto || r.costo || r.foto">
    <p *ngIf="d.motivo"><b>Para qué:</b> {{ d.motivo }}</p>
    <p *ngIf="d.proyecto"><b>Proyecto:</b> {{ d.proyecto }}</p>
    <p *ngIf="r.costo"><b>Costo total:</b> {{ r.costo | currency:'MXN':'symbol-narrow' }} · {{ d.comprador==='COMPRAS_MAYOR' ? 'compra mayor' : 'compra menor' }}</p>
    <a *ngIf="r.foto" [href]="r.foto" target="_blank" rel="noopener">Ver la foto de referencia</a>
  </div>
  <p class="aviso" *ngIf="r.estado==='POR_REVISAR' && d.motivoDevuelto"><b>{{ d.devueltoPor }} no la aprobó:</b> {{ d.motivoDevuelto }}</p>

  <div class="caja toca" *ngIf="r.acciones?.length">
    <p class="err" *ngIf="error" role="alert">{{ error }}</p>

    <ng-container *ngIf="!modo">
      <ng-container *ngIf="puede('enviar')">
        <h3>Revisa y envía a validación</h3>
        <p class="aviso" *ngIf="firmantes && (!jefes.length || !direccion.length)">Falta dar de alta a {{ !jefes.length ? 'los jefes de proyecto' : 'alta dirección' }}. Un administrador lo hace en Ajustes → Validación de requisiciones.</p>
        <div class="dos">
          <label>Jefe de proyecto<select [(ngModel)]="idJefe"><option [ngValue]="null" disabled>Elige</option><option *ngFor="let f of jefes" [ngValue]="f.id_firmante">{{ f.nombre }}{{ f.registrado ? '' : ' (sin registrar)' }}</option></select></label>
          <label>Alta Dirección<select [(ngModel)]="idDireccion"><option [ngValue]="null" disabled>Elige</option><option *ngFor="let f of direccion" [ngValue]="f.id_firmante">{{ f.nombre }}{{ f.registrado ? '' : ' (sin registrar)' }}</option></select></label>
        </div>
        <div class="fila">
          <button class="b" [disabled]="ocupado || !idJefe || !idDireccion" (click)="hacer('enviar', { idJefe: idJefe, idDireccion: idDireccion })">Enviar a validación</button>
          <button class="b claro" [disabled]="ocupado" (click)="editar()">Corregir</button>
          <button class="b rojo" [disabled]="ocupado" (click)="abrir('rechazar')">Rechazar</button>
        </div>
      </ng-container>

      <ng-container *ngIf="puede('enlace')">
        <h3>Falta la firma de {{ r.estado==='EN_JEFE' ? d.nombreJefe : d.nombreDireccion }}</h3>
        <p *ngIf="r.estado==='EN_DIRECCION'">{{ d.nombreJefe }} ya autorizó y desde su pantalla se la pasa a Dirección. Usa este botón solo si hace falta reenviarla.</p>
        <ng-container *ngIf="enlace; else sinEnlace">
          <p *ngIf="res.correoEnviado">El enlace se está enviando a su correo. También puedes copiarlo.</p>
          <p *ngIf="!res.correoEnviado">Mándale su enlace personal por WhatsApp. Vence en 7 días.</p>
          <p class="aviso" *ngIf="!res.registrado">Todavía no registra su firma: también necesita el código de activación que da el administrador.</p>
          <input [value]="enlace" readonly aria-label="Enlace para firmar" (focus)="$any($event.target).select()">
          <div class="fila" style="margin-top:10px">
            <a class="b wa" [href]="whatsapp" target="_blank" rel="noopener">Enviar por WhatsApp</a>
            <button class="b claro" (click)="copiarEnlace()">{{ copiado ? 'Copiado ✓' : 'Copiar enlace' }}</button>
            <a class="b claro" style="text-decoration:none" [href]="enlace + '&equipo=prestado'" target="_blank" rel="noopener">Firmar en este equipo con su PIN</a>
          </div>
        </ng-container>
        <ng-template #sinEnlace><button class="b" [disabled]="ocupado" (click)="hacer('enlace')">{{ r.estado==='EN_DIRECCION' ? 'Reenviar a Dirección' : 'Preparar enlace para WhatsApp' }}</button></ng-template>
        <div style="margin-top:10px"><button class="b claro" [disabled]="ocupado" (click)="abrir('regresar')">Regresar a revisión</button></div>
      </ng-container>

      <ng-container *ngIf="puede('costo')">
        <h3>Fija el costo</h3>
        <p *ngIf="d.stock==='NO'">Inventario confirmó que no hay en existencia.</p>
        <label>Costo total en pesos<input type="number" min="0.01" step="0.01" inputmode="decimal" [(ngModel)]="costo"></label>
        <div class="fila"><button class="b" [disabled]="ocupado || !(+costo > 0)" (click)="hacer('costo', { costo: costo })">Guardar costo</button>
          <button class="b claro" [disabled]="ocupado" (click)="abrir('stock')">Preguntar por existencia</button>
          <button class="b rojo" [disabled]="ocupado" (click)="abrir('rechazar')">Rechazar</button></div>
      </ng-container>

      <ng-container *ngIf="puede('comprar')">
        <h3>Te toca comprarla</h3>
        <div class="fila"><button class="b" [disabled]="ocupado" (click)="abrir('comprar')">Marcar como comprada</button>
          <button class="b claro" [disabled]="ocupado" (click)="abrir('stock')">Preguntar por existencia</button>
          <button class="b rojo" [disabled]="ocupado" (click)="abrir('rechazar')">Rechazar</button></div>
      </ng-container>

      <ng-container *ngIf="puede('responderStock')">
        <h3>¿Hay en existencia?</h3>
        <p *ngIf="d.notaStock">Compras dice: {{ d.notaStock }}</p>
        <label>Nota (opcional)<input maxlength="300" [(ngModel)]="nota"></label>
        <div class="fila"><button class="b" [disabled]="ocupado" (click)="hacer('responderStock', { hay: true, nota: nota })">Sí hay, se entrega</button>
          <button class="b claro" [disabled]="ocupado" (click)="hacer('responderStock', { hay: false, nota: nota })">No hay, que se compre</button></div>
      </ng-container>

      <ng-container *ngIf="puede('recibir')">
        <h3>Compra realizada</h3>
        <p>Cuando llegue, confírmalo aquí y después da de alta el bien en el inventario.</p>
        <button class="b" [disabled]="ocupado" (click)="abrir('recibir')">Confirmar que llegó</button>
      </ng-container>
    </ng-container>

    <ng-container *ngIf="modo==='editar'">
      <h3>Corregir la solicitud</h3>
      <div class="dos"><label>Área<input maxlength="80" [(ngModel)]="e.area"></label><label>Cargo<input maxlength="80" [(ngModel)]="e.cargo"></label>
        <label>Proyecto<input maxlength="120" [(ngModel)]="e.proyecto"></label><label>Para cuándo<input type="date" [(ngModel)]="e.fechaRequerida"></label></div>
      <label>Para qué<textarea rows="2" maxlength="300" [(ngModel)]="e.motivo"></textarea></label>
      <div class="item" *ngFor="let p of e.partidas; let i = index">
        <label>Descripción<input maxlength="160" [(ngModel)]="p.descripcion"></label>
        <div class="dos"><label>Cantidad<input type="number" min="0" step="any" [(ngModel)]="p.cantidad"></label><label>Unidad<input maxlength="12" [(ngModel)]="p.unidad"></label></div>
        <label>Tipo<select [(ngModel)]="p.categoria"><option *ngFor="let c of categorias" [ngValue]="c.k">{{ c.t }}</option></select></label>
        <label>Observaciones<input maxlength="160" [(ngModel)]="p.observaciones"></label>
        <button class="b rojo" *ngIf="e.partidas.length > 1" (click)="e.partidas.splice(i, 1)">Quitar</button>
      </div>
      <div class="fila"><button class="b" [disabled]="ocupado" (click)="hacer('editar', e)">Guardar cambios</button>
        <button class="b claro" [disabled]="ocupado || e.partidas.length >= 30" (click)="e.partidas.push({ descripcion: '', cantidad: 1, unidad: 'PZA', categoria: 'O', observaciones: '' })">Agregar partida</button>
        <button class="b claro" [disabled]="ocupado" (click)="modo=''">Atrás</button></div>
    </ng-container>

    <ng-container *ngIf="modo && modo!=='editar'">
      <h3>{{ textos[modo].t }}</h3>
      <p *ngIf="modo==='regresar'">Se quitan las firmas de validación y tendrás que enviarla otra vez.</p>
      <label *ngIf="modo!=='regresar'">{{ textos[modo].n }}<textarea rows="2" maxlength="300" [(ngModel)]="nota"></textarea></label>
      <div class="fila"><button class="b" [disabled]="ocupado || (modo==='rechazar' && !nota.trim())" (click)="hacer(modo, { nota: nota, motivo: nota })">{{ textos[modo].b }}</button>
        <button class="b claro" [disabled]="ocupado" (click)="modo=''">Atrás</button></div>
    </ng-container>
  </div>

  <div class="caja" *ngIf="r.eventos?.length">
    <h3>Historial</h3>
    <p *ngFor="let x of r.eventos"><b>{{ x.quien }}</b> · {{ x.texto }}<br><small>{{ x.fecha | date:'dd/MM/yyyy HH:mm' }}</small></p>
  </div>`,
  styles: [ESTILOS]
})
export class RequisicionPasosComponent implements OnChanges {
  @Input() r: any = {};
  @Input() categorias: { k: string; t: string }[] = [];
  @Output() cambio = new EventEmitter<any>();

  firmantes: any[] | null = null;
  idJefe: number | null = null;
  idDireccion: number | null = null;
  costo: any = null;
  nota = '';
  modo = '';
  e: any = {};
  enlace = '';
  res: any = {};
  copiado = false;
  ocupado = false;
  error = '';
  readonly textos: Record<string, { t: string; n: string; b: string }> = {
    rechazar: { t: 'Rechazar la requisición', n: '¿Por qué se rechaza?', b: 'Rechazar' },
    regresar: { t: '¿Regresarla a revisión?', n: '', b: 'Sí, regresarla' },
    stock: { t: 'Preguntar a inventario', n: 'Nota (opcional)', b: 'Preguntar' },
    comprar: { t: 'Marcar como comprada', n: 'Proveedor, factura o nota (opcional)', b: 'Confirmar compra' },
    recibir: { t: 'Confirmar que llegó', n: 'Nota (opcional)', b: 'Confirmar' }
  };

  constructor(private http: HttpClient) {}

  get d(): any { return this.r?.datos || {}; }
  get jefes(): any[] { return (this.firmantes || []).filter(f => f.nivel === 'JEFE'); }
  get direccion(): any[] { return (this.firmantes || []).filter(f => f.nivel === 'DIRECCION'); }
  puede(a: string): boolean { return (this.r?.acciones || []).includes(a); }

  ngOnChanges(c: SimpleChanges): void {
    const antes = c['r']?.previousValue;
    if (antes && antes.estado !== this.r.estado && !this.r.resultado?.enlace) this.enlace = '';
    if (c['r'] && this.puede('enviar') && !this.firmantes) this.cargarFirmantes();
  }

  private cargarFirmantes(): void {
    this.http.get<any[]>(API_URL + '/requisiciones/firmantes/' + this.r.idSede).subscribe({
      next: l => {
        this.firmantes = l || [];
        const elegir = (lista: any[], antes: any) => lista.find(f => f.id_firmante === antes)?.id_firmante ?? (lista.length === 1 ? lista[0].id_firmante : null);
        this.idJefe = elegir(this.jefes, this.d.idJefe);
        this.idDireccion = elegir(this.direccion, this.d.idDireccion);
      },
      error: e => this.error = mensaje(e)
    });
  }

  abrir(m: string): void { this.modo = m; this.nota = ''; this.error = ''; }

  editar(): void {
    const { area, cargo, proyecto, motivo, fechaRequerida, partidas } = this.d;
    this.e = JSON.parse(JSON.stringify({ area, cargo, proyecto, motivo, fechaRequerida, partidas }));
    this.modo = 'editar';
    this.error = '';
  }

  hacer(accion: string, datos: any = {}): void {
    if (this.ocupado) return;
    this.ocupado = true; this.error = '';
    this.http.post<any>(API_URL + '/requisiciones/' + this.r.idDocumento + '/paso/' + accion, datos).subscribe({
      next: x => {
        this.ocupado = false; this.modo = ''; this.nota = ''; this.copiado = false;
        this.res = x.resultado || {};
        this.enlace = this.res.enlace ? location.origin + '/firmar.html#t=' + this.res.enlace : '';
        this.cambio.emit(x);
      },
      error: e => { this.ocupado = false; this.error = mensaje(e); }
    });
  }

  get whatsapp(): string {
    const que = (this.d.partidas || []).slice(0, 3).map((p: any) => p.cantidad + ' ' + p.unidad + ' ' + p.descripcion).join(', ') + ((this.d.partidas || []).length > 3 ? '…' : '');
    return enlaceWhatsapp('Hola, ' + this.res.firmante + '. Tienes una requisición por validar en DOZZER.\n\n' + this.r.folio + ' · ' + this.d.solicitante + '\n' + que
      + '\n\nRevísala y decide aquí (enlace personal, vence en 7 días):\n' + this.enlace);
  }

  async copiarEnlace(): Promise<void> { this.copiado = await copiar(this.enlace); }
}

// Ajustes → Validación de requisiciones
@Component({
  selector: 'dz-rq-config',
  standalone: true,
  imports: [CommonModule, FormsModule],
  template: `
  <p *ngIf="!c && !error">Cargando…</p>
  <p class="err" *ngIf="error" role="alert">{{ error }}</p>
  <ng-container *ngIf="c">
    <div class="caja toca" *ngIf="nuevo">
      <h3>Acceso de {{ nuevo.nombre }}</h3>
      <p>El código se muestra solo esta vez. Dáselo en persona o por llamada, <b>nunca junto con el enlace</b>. Ambos vencen en 7 días.</p>
      <p>Código: <b class="cod">{{ nuevo.codigo }}</b></p>
      <label>Enlace para registrarse<input [value]="nuevo.enlace" readonly (focus)="$any($event.target).select()"></label>
      <div class="fila"><a class="b wa" [href]="nuevo.whatsapp" target="_blank" rel="noopener">Enviar enlace por WhatsApp</a><button class="b claro" (click)="copiarNuevo()">{{ nuevo.copiado ? 'Copiado ✓' : 'Copiar enlace' }}</button><button class="b claro" (click)="nuevo=null">Listo</button></div>
    </div>

    <div class="caja">
      <h3>Quién firma (sin usuario)</h3>
      <div class="item" *ngFor="let f of c.firmantes">
        <p><b>{{ f.nombre }}</b> · {{ f.nivel==='JEFE' ? 'Jefe de proyecto' : 'Alta Dirección' }} · {{ f.sede || 'Todas las sedes' }}<br>
          <small>{{ f.bloqueado ? 'PIN bloqueado' : f.registrado ? 'Firma registrada' + (f.huellas ? ' · con huella' : ' · con PIN') : 'Sin registrar' }}{{ f.correo ? ' · ' + f.correo : '' }}</small></p>
        <ng-container *ngIf="confirmar!=='f' + f.id_firmante && confirmar!=='c' + f.id_firmante">
          <div class="fila"><button class="b claro" [disabled]="ocupado" (click)="f.registrado ? confirmar='c' + f.id_firmante : codigo(f)">{{ f.registrado ? 'Restablecer acceso' : 'Generar código' }}</button>
            <button class="b rojo" [disabled]="ocupado" (click)="confirmar='f' + f.id_firmante">Quitar</button></div>
        </ng-container>
        <div class="fila" *ngIf="confirmar==='c' + f.id_firmante"><span>Se borran su firma, PIN y huellas. ¿Seguir?</span><button class="b" [disabled]="ocupado" (click)="codigo(f)">Sí, restablecer</button><button class="b claro" (click)="confirmar=''">No</button></div>
        <div class="fila" *ngIf="confirmar==='f' + f.id_firmante"><span>Ya no podrá firmar. ¿Quitar?</span><button class="b rojo" [disabled]="ocupado" (click)="quitar('firmantes', f.id_firmante)">Sí, quitar</button><button class="b claro" (click)="confirmar=''">No</button></div>
      </div>
      <div class="dos">
        <label>Nombre<input maxlength="180" [(ngModel)]="f.nombre"></label>
        <label>Nivel<select [(ngModel)]="f.nivel"><option value="JEFE">Jefe de proyecto</option><option value="DIRECCION">Alta Dirección</option></select></label>
        <label>Cargo (opcional)<input maxlength="120" [(ngModel)]="f.cargo"></label>
        <label>Correo (opcional)<input type="email" maxlength="180" [(ngModel)]="f.correo"></label>
        <label>Sede<select [(ngModel)]="f.idSede"><option [ngValue]="null">Todas las sedes</option><option *ngFor="let s of c.sedes" [ngValue]="s.id_sede">{{ s.nombre_sede }}</option></select></label>
      </div>
      <button class="b" [disabled]="ocupado || f.nombre.trim().length < 3" (click)="agregarFirmante()">Agregar</button>
    </div>

    <div class="caja">
      <h3>Quién opera dentro de DOZZER</h3>
      <p>Si una función no tiene a nadie, le llega a los administradores.</p>
      <div *ngFor="let g of funciones">
        <p><b>{{ g.t }}</b></p>
        <div class="item fila" *ngFor="let x of de(g.k)"><span style="flex:1">{{ x.nombre }} · {{ x.sede || 'Todas las sedes' }}</span><button class="b rojo" [disabled]="ocupado" (click)="quitar('responsables', x.id_responsable)">Quitar</button></div>
        <p *ngIf="!de(g.k).length"><small>Sin asignar</small></p>
      </div>
      <div class="dos">
        <label>Función<select [(ngModel)]="p.funcion"><option *ngFor="let g of funciones" [ngValue]="g.k">{{ g.t }}</option></select></label>
        <label>Persona<select [(ngModel)]="p.idUsuario"><option [ngValue]="null" disabled>Elige</option><option *ngFor="let u of c.usuarios" [ngValue]="u.id_usuario">{{ u.nombre }}</option></select></label>
        <label>Sede<select [(ngModel)]="p.idSede"><option [ngValue]="null">Todas las sedes</option><option *ngFor="let s of c.sedes" [ngValue]="s.id_sede">{{ s.nombre_sede }}</option></select></label>
      </div>
      <button class="b" [disabled]="ocupado || !p.idUsuario" (click)="agregarResponsable()">Asignar</button>
    </div>
  </ng-container>`,
  styles: [ESTILOS + '.cod{font-size:24px;letter-spacing:.12em;color:#14243a}']
})
export class RequisicionConfigComponent implements OnInit {
  c: any = null;
  error = '';
  ocupado = false;
  confirmar = '';
  nuevo: any = null;
  f: any = { nombre: '', nivel: 'JEFE', cargo: '', correo: '', idSede: null };
  p: any = { funcion: 'REVISOR', idUsuario: null, idSede: null };
  readonly funciones = [
    { k: 'REVISOR', t: 'Revisa y envía a firma' }, { k: 'COMPRAS_MAYOR', t: 'Compras: fija el costo y compra lo mayor' },
    { k: 'COMPRAS_MENOR', t: 'Compras: compra lo menor' }, { k: 'INVENTARIO', t: 'Inventario: valida existencia y recibe' }
  ];
  private url = API_URL + '/requisiciones/config';

  constructor(private http: HttpClient) {}
  ngOnInit(): void { this.pedir(() => firstValueFrom(this.http.get(this.url))); }
  de(k: string): any[] { return this.c.responsables.filter((x: any) => x.funcion === k); }

  private async pedir(f: () => Promise<any>): Promise<boolean> {
    if (this.ocupado) return false;
    this.ocupado = true; this.error = '';
    try { this.c = await f(); this.confirmar = ''; return true; }
    catch (e) { this.error = mensaje(e); return false; }
    finally { this.ocupado = false; }
  }

  async agregarFirmante(): Promise<void> {
    if (await this.pedir(() => firstValueFrom(this.http.post(this.url + '/firmantes', this.f)))) this.f = { ...this.f, nombre: '', cargo: '', correo: '' };
  }
  async agregarResponsable(): Promise<void> {
    if (await this.pedir(() => firstValueFrom(this.http.post(this.url + '/responsables', this.p)))) this.p = { ...this.p, idUsuario: null };
  }
  quitar(que: string, id: number): void { this.pedir(() => firstValueFrom(this.http.delete(this.url + '/' + que + '/' + id))); }

  codigo(f: any): void {
    this.pedir(async () => {
      const r: any = await firstValueFrom(this.http.post(this.url + '/firmantes/' + f.id_firmante + '/codigo', {}));
      const enlace = location.origin + '/firmar.html#t=' + r.enlace;
      // El código NO va en el mensaje: se da en persona o por llamada
      this.nuevo = { nombre: f.nombre, codigo: r.codigo, enlace, whatsapp: enlaceWhatsapp('Hola, ' + f.nombre + '. Registra tu firma en DOZZER para validar requisiciones (enlace personal, vence en 7 días):\n' + enlace
        + '\n\nTe pedirá un código de activación que te daremos en persona o por llamada.') };
      return firstValueFrom(this.http.get(this.url));
    });
  }
  async copiarNuevo(): Promise<void> { this.nuevo.copiado = await copiar(this.nuevo.enlace); }
}

// Código QR de cada sede para pedir sin usuario
@Component({
  selector: 'dz-rq-qr',
  standalone: true,
  imports: [CommonModule, FormsModule],
  template: `
  <p class="err" *ngIf="error" role="alert">{{ error }}</p>
  <p *ngIf="!lista && !error">Cargando…</p>
  <ng-container *ngIf="lista">
    <label *ngIf="lista.length > 1">Sede<select [(ngModel)]="sel" (ngModelChange)="dibujar()"><option *ngFor="let s of lista" [ngValue]="s">{{ s.sede }}</option></select></label>
    <div *ngIf="sel" style="text-align:center">
      <h3 style="margin-top:10px">{{ sel.sede }}</h3>
      <img *ngIf="img" [src]="img" alt="Código QR para solicitar" width="260" height="260">
      <p>Quien lo escanee puede pedir material o equipo sin usuario.</p>
      <div class="fila" style="justify-content:center">
        <a class="b" style="text-decoration:none" [href]="img" [download]="'QR requisiciones ' + sel.sede + '.png'">Descargar para imprimir</a>
        <a class="b claro" style="text-decoration:none" [href]="url" target="_blank" rel="noopener">Abrir el formulario</a>
      </div>
    </div>
  </ng-container>`,
  styles: [ESTILOS]
})
export class RequisicionQrComponent implements OnInit {
  lista: any[] | null = null;
  sel: any = null;
  img = '';
  url = '';
  error = '';
  constructor(private http: HttpClient) {}
  ngOnInit(): void {
    this.http.get<any[]>(API_URL + '/requisiciones/qr').subscribe({
      next: l => { this.lista = l || []; this.sel = this.lista[0] || null; if (this.sel) this.dibujar(); else this.error = 'No revisas ninguna sede.'; },
      error: e => this.error = mensaje(e)
    });
  }
  async dibujar(): Promise<void> {
    this.url = location.origin + '/pedir.html?s=' + encodeURIComponent(this.sel.codigo);
    this.img = await QRCode.toDataURL(this.url, { errorCorrectionLevel: 'M', margin: 2, width: 900 });
  }
}

// Ventana que muestra la configuración o el código QR
@Component({
  selector: 'dz-rq-panel',
  standalone: true,
  imports: [CommonModule, RequisicionConfigComponent, RequisicionQrComponent],
  template: `
  <div class="fondo" *ngIf="panel">
    <div class="hoja" role="dialog" aria-modal="true">
      <div class="cab">
        <div><h2>{{ panel==='qr' ? 'Código QR para pedir' : 'Validación de requisiciones' }}</h2>
          <p>{{ panel==='qr' ? 'Imprímelo y pégalo en la sede.' : 'Una sede usa este proceso cuando tiene al menos un jefe de proyecto y alguien de Alta Dirección.' }}</p></div>
        <button title="Cerrar" aria-label="Cerrar" (click)="panelChange.emit('')">×</button>
      </div>
      <div class="cuerpo">
        <dz-rq-config *ngIf="panel==='config'"></dz-rq-config>
        <dz-rq-qr *ngIf="panel==='qr'"></dz-rq-qr>
      </div>
    </div>
  </div>`,
  styles: [`
    .fondo{position:fixed;inset:0;z-index:150;display:grid;place-items:center;padding:16px;background:#0f1b2d8c}
    .hoja{width:min(620px,100%);max-height:min(90vh,900px);display:flex;flex-direction:column;background:#fff;border-radius:20px;overflow:hidden}
    .cab{display:flex;gap:12px;justify-content:space-between;align-items:flex-start;padding:18px 18px 10px}
    .cab h2{margin:0;font-size:19px}.cab p{margin:4px 0 0;color:#6b7a8d;font-size:14px}
    .cab button{width:38px;height:38px;flex:none;border:0;border-radius:50%;background:#eef1f5;font-size:22px;cursor:pointer}
    .cuerpo{overflow-y:auto;padding:8px 18px 18px}
    @media(max-width:600px){.fondo{padding:0;place-items:end stretch}.hoja{max-height:92vh;border-radius:20px 20px 0 0}}
  `]
})
export class RequisicionPanelComponent {
  @Input() panel: '' | 'config' | 'qr' = '';
  @Output() panelChange = new EventEmitter<'' | 'config' | 'qr'>();
}
