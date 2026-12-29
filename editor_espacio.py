"""Editor de calendario y registros locales para el espacio SQLite."""
import calendar
from datetime import date
import tkinter as tk
from tkinter import ttk, messagebox

from espacio_trabajo import fechas_rotacion
import generar_cartas as g

MESES = ("Enero","Febrero","Marzo","Abril","Mayo","Junio","Julio","Agosto","Septiembre","Octubre","Noviembre","Diciembre")


def marco_desplazable(padre, padding=8):
    """Contenedor adaptable con barra vertical visible aun con pantallas pequeñas."""
    exterior=ttk.Frame(padre)
    exterior.columnconfigure(0,weight=1);exterior.rowconfigure(0,weight=1)
    color=ttk.Style(padre).lookup("TFrame","background") or "#F2F5F4"
    lienzo=tk.Canvas(exterior,highlightthickness=0,bd=0,background=color)
    barra=ttk.Scrollbar(exterior,orient="vertical",command=lienzo.yview)
    lienzo.configure(yscrollcommand=barra.set)
    lienzo.grid(row=0,column=0,sticky="nsew")
    barra.grid(row=0,column=1,sticky="ns")
    interior=ttk.Frame(lienzo,padding=padding)
    ventana=lienzo.create_window((0,0),window=interior,anchor="nw")
    interior.bind("<Configure>",lambda e:lienzo.configure(scrollregion=lienzo.bbox("all")))
    lienzo.bind("<Configure>",lambda e:lienzo.itemconfigure(ventana,width=e.width))
    def rueda(e):
        pasos = -1 if getattr(e,"num",0)==4 else 1 if getattr(e,"num",0)==5 else (-1 if e.delta>0 else 1)
        lienzo.yview_scroll(pasos,"units")
    for w in (lienzo,interior):
        w.bind("<MouseWheel>",rueda)
        w.bind("<Button-4>",rueda)
        w.bind("<Button-5>",rueda)
    return exterior,interior


class EditorEspacio:
    def __init__(self, root, espacio, al_guardar):
        self.espacio, self.al_guardar = espacio, al_guardar
        self.ventana = tk.Toplevel(root)
        self.ventana.title("Espacio de trabajo · Calendario y registros")
        ancho=min(1040, max(680, root.winfo_screenwidth()-80))
        alto=min(700, max(320, root.winfo_screenheight()-130))
        self.ventana.geometry(f"{ancho}x{alto}")
        self.ventana.minsize(min(860,ancho),min(320,alto))
        self.ventana.transient(root)
        self.ventana.grab_set()
        ttk.Label(self.ventana,text="Planificación de prácticas",style="Title.TLabel").pack(anchor="w",padx=20,pady=(16,0))
        ttk.Label(self.ventana,text="Los cambios se guardan en SQLite. Los Excel originales quedan intactos.",style="Subtitle.TLabel").pack(anchor="w",padx=20,pady=(0,12))
        self.tabs=ttk.Notebook(self.ventana)
        self.tabs.pack(fill="both",expand=True,padx=20,pady=(0,20))
        self.cal=ttk.Frame(self.tabs,padding=12);self.tabs.add(self.cal,text="Calendario y grupos")
        self.alumnos=ttk.Frame(self.tabs,padding=12);self.tabs.add(self.alumnos,text="Alumnos")
        self.tutores=ttk.Frame(self.tabs,padding=12);self.tabs.add(self.tutores,text="Tutores")
        self.rot=tk.StringVar()
        self.inicio=tk.StringVar();self.fin=tk.StringVar();self.campo=tk.StringVar();self.alumno=tk.StringVar()
        datos=self.espacio.grilla()
        fechas=[f for inf in datos.values() for f in fechas_rotacion(inf["fecha_str"])[:1]]
        inicial=min(fechas) if fechas else date.today()
        self.anio,self.mes=inicial.year,inicial.month
        self._construir_calendario()
        self._construir_alumnos()
        self._construir_tutores()
        if datos:
            self.rot.set(g.ordenar_rotaciones(datos)[0]); self._seleccionar_rotacion()
        self._dibujar()

    def _construir_calendario(self):
        self.cal.columnconfigure(0,weight=3);self.cal.columnconfigure(1,weight=2);self.cal.rowconfigure(1,weight=1)
        nav=ttk.Frame(self.cal);nav.grid(row=0,column=0,sticky="ew",pady=(0,8))
        ttk.Button(nav,text="‹",command=lambda:self._mover(-1)).pack(side="left")
        self.titulo=ttk.Label(nav,font=("Segoe UI",14,"bold"));self.titulo.pack(side="left",padx=12)
        ttk.Button(nav,text="›",command=lambda:self._mover(1)).pack(side="left")
        self.grid=ttk.Frame(self.cal);self.grid.grid(row=1,column=0,sticky="nsew",padx=(0,12))
        for col in range(7):self.grid.columnconfigure(col,weight=1,uniform="dias")
        for row in range(1,7):self.grid.rowconfigure(row,weight=1)
        contenedor,panel=marco_desplazable(self.cal,padding=8)
        contenedor.grid(row=0,column=1,rowspan=2,sticky="nsew")
        panel.columnconfigure(1,weight=1)
        ttk.Label(panel,text="Editar rotación",font=("Segoe UI",13,"bold")).grid(row=0,column=0,columnspan=2,sticky="w")
        ttk.Label(panel,text="Rotación").grid(row=1,column=0,sticky="w")
        self.combo_rot=ttk.Combobox(panel,textvariable=self.rot,values=g.ordenar_rotaciones(self.espacio.grilla()),state="readonly")
        self.combo_rot.grid(row=1,column=1,sticky="ew",pady=4);self.combo_rot.bind("<<ComboboxSelected>>",lambda e:self._seleccionar_rotacion())
        ttk.Label(panel,text="Inicio (DD-MM-AAAA)").grid(row=2,column=0,sticky="w")
        ttk.Entry(panel,textvariable=self.inicio).grid(row=2,column=1,sticky="ew",pady=4)
        ttk.Label(panel,text="Fin (opcional)").grid(row=3,column=0,sticky="w")
        ttk.Entry(panel,textvariable=self.fin).grid(row=3,column=1,sticky="ew",pady=4)
        ttk.Button(panel,text="Guardar fechas",style="Accent.TButton",command=self._guardar_fecha).grid(row=4,column=0,columnspan=2,sticky="ew",pady=(4,8))
        ttk.Label(panel,text="Campos clínicos",font=("Segoe UI",11,"bold")).grid(row=5,column=0,columnspan=2,sticky="w")
        grupos_marco=ttk.Frame(panel)
        grupos_marco.grid(row=6,column=0,columnspan=2,sticky="ew",pady=(4,6))
        self.grupos=ttk.Treeview(grupos_marco,columns=("campo","cantidad"),show="headings",height=4,selectmode="browse")
        self.grupos.heading("campo",text="Campo clínico");self.grupos.heading("cantidad",text="Alumnos")
        self.grupos.column("campo",width=175,anchor="w");self.grupos.column("cantidad",width=64,stretch=False,anchor="center")
        self.grupos.pack(side="left",fill="both",expand=True)
        barra_grupos=ttk.Scrollbar(grupos_marco,orient="vertical",command=self.grupos.yview)
        barra_grupos.pack(side="right",fill="y");self.grupos.configure(yscrollcommand=barra_grupos.set)
        self.grupos.bind("<<TreeviewSelect>>",self._seleccionar_grupo)
        self.lbl_grupo=ttk.Label(panel,text="Selecciona un campo para ver sus alumnos.",wraplength=260)
        self.lbl_grupo.grid(row=7,column=0,columnspan=2,sticky="w",pady=(4,0))
        lista_marco=ttk.Frame(panel)
        lista_marco.grid(row=8,column=0,columnspan=2,sticky="ew",pady=4)
        self.nombres=tk.Listbox(lista_marco,height=4,exportselection=False)
        self.nombres.pack(side="left",fill="both",expand=True)
        sb=ttk.Scrollbar(lista_marco,orient="vertical",command=self.nombres.yview)
        sb.pack(side="right",fill="y");self.nombres.configure(yscrollcommand=sb.set)
        ttk.Button(panel,text="Quitar alumno seleccionado",command=self._quitar).grid(row=9,column=0,columnspan=2,sticky="ew",pady=3)
        ttk.Label(panel,text="Añadir alumno a un campo",font=("Segoe UI",11,"bold")).grid(row=10,column=0,columnspan=2,sticky="w",pady=(10,4))
        ttk.Label(panel,text="Campo").grid(row=11,column=0,sticky="w")
        self.combo_campos=ttk.Combobox(panel,textvariable=self.campo)
        self.combo_campos.grid(row=11,column=1,sticky="ew",pady=3)
        ttk.Label(panel,text="Alumno").grid(row=12,column=0,sticky="w")
        ttk.Combobox(panel,textvariable=self.alumno,state="readonly",values=[a["nombre_original"] for a in self.espacio.maestro().values()]).grid(row=12,column=1,sticky="ew",pady=3)
        ttk.Button(panel,text="Añadir a rotación",style="Secondary.TButton",command=self._asignar).grid(row=13,column=0,columnspan=2,sticky="ew",pady=4)
        ttk.Label(panel,text="Haz clic en un día para cambiar el inicio; confirma con Guardar fechas.",wraplength=280).grid(row=14,column=0,columnspan=2,sticky="w",pady=6)
        self.alerta=ttk.Label(self.cal,wraplength=600)
        self.alerta.grid(row=2,column=0,sticky="w",pady=6)

    def _mover(self,delta):
        self.mes+=delta
        if self.mes==0:self.mes=12;self.anio-=1
        if self.mes==13:self.mes=1;self.anio+=1
        self._dibujar()

    def _dibujar(self):
        for w in self.grid.winfo_children():w.destroy()
        self.titulo.config(text=f"{MESES[self.mes-1]} {self.anio}")
        dias=("Lun","Mar","Mié","Jue","Vie","Sáb","Dom")
        for col,nombre in enumerate(dias):ttk.Label(self.grid,text=nombre,anchor="center").grid(row=0,column=col,sticky="ew",pady=4)
        rotaciones=self.espacio.grilla()
        for i,semana in enumerate(calendar.Calendar().monthdayscalendar(self.anio,self.mes),1):
            for j,dia in enumerate(semana):
                if not dia:continue
                fecha=date(self.anio,self.mes,dia)
                codigos=[]
                for codigo,info in rotaciones.items():
                    fs=fechas_rotacion(info["fecha_str"])
                    if fs and (fs[0]==fecha or (len(fs)>1 and 0 <= (fs[-1]-fs[0]).days <= 90 and fs[0]<=fecha<=fs[-1])):codigos.append(codigo)
                text=str(dia)+("\n"+" · ".join(codigos) if codigos else "")
                ttk.Button(self.grid,text=text,style="Secondary.TButton" if codigos else "TButton",
                           command=lambda dia=dia,cs=codigos:self._dia(dia,cs)).grid(row=i,column=j,sticky="nsew",padx=2,pady=2)
        anomalas=[]
        for codigo,info in rotaciones.items():
            fs=fechas_rotacion(info["fecha_str"])
            if not fs or (len(fs)>1 and (fs[-1]<fs[0] or (fs[-1]-fs[0]).days>90)):anomalas.append(codigo)
        self.alerta.configure(text="Fechas para revisar: "+", ".join(anomalas) if anomalas else "Selecciona una rotación o mueve su fecha desde el calendario.")

    def _dia(self,dia,codigos):
        if codigos:self.rot.set(codigos[0]);self._seleccionar_rotacion()
        elif self.rot.get():self.inicio.set(date(self.anio,self.mes,dia).strftime("%d-%m-%Y"))

    def _seleccionar_rotacion(self):
        info=self.espacio.grilla().get(self.rot.get(),{})
        fs=fechas_rotacion(info.get("fecha_str",""))
        self.inicio.set(fs[0].strftime("%d-%m-%Y") if fs else "")
        self.fin.set(fs[-1].strftime("%d-%m-%Y") if len(fs)>1 else "")
        anterior=getattr(self,"grupo_activo",None)
        self.grupo_activo=None
        self._campos_por_fila={}
        for item in self.grupos.get_children():self.grupos.delete(item)
        self.nombres.delete(0,tk.END)
        self.lbl_grupo.configure(text="Selecciona un campo para ver sus alumnos.")
        for campo,nombres in info.get("campos",{}).items():
            fila=self.grupos.insert("", "end",values=(g.resumir_campo(campo),len(nombres)))
            self._campos_por_fila[fila]=campo
            if campo==anterior:self.grupos.selection_set(fila)
        campos=sorted(set(info.get("campos",{}))|{t["campo"] for t in self.espacio.tutores()})
        self.combo_campos["values"]=campos
        if campos and self.campo.get() not in campos:self.campo.set(campos[0])
        if self.grupos.selection():self._seleccionar_grupo()

    def _seleccionar_grupo(self,event=None):
        seleccion=self.grupos.selection()
        if not seleccion:return
        campo=self._campos_por_fila.get(seleccion[0])
        if not campo:return
        self.grupo_activo=campo
        self.campo.set(campo)
        nombres=self.espacio.grilla().get(self.rot.get(),{}).get("campos",{}).get(campo,[])
        self.lbl_grupo.configure(text=f"{campo} · {len(nombres)} alumnos")
        self.nombres.delete(0,tk.END)
        for nombre in nombres:self.nombres.insert(tk.END,nombre)

    def _guardar_fecha(self):
        try:self.espacio.actualizar_rotacion(self.rot.get(),self.inicio.get(),self.fin.get())
        except Exception as e:messagebox.showerror("Fecha inválida",str(e),parent=self.ventana);return
        self.al_guardar();self._dibujar()

    def _asignar(self):
        try:self.espacio.asignar(self.rot.get(),self.campo.get(),self.alumno.get())
        except Exception as e:messagebox.showerror("No se pudo asignar",str(e),parent=self.ventana);return
        self.grupo_activo=self.campo.get()
        self.al_guardar();self._seleccionar_rotacion();self._dibujar()

    def _quitar(self):
        seleccion=self.nombres.curselection()
        if not seleccion or not self.grupo_activo:return
        campo,nombre=self.grupo_activo,self.nombres.get(seleccion[0])
        if messagebox.askyesno("Quitar asignación",f"¿Quitar {nombre} de {self.rot.get()}?",parent=self.ventana):
            self.espacio.quitar(self.rot.get(),campo,nombre);self.al_guardar();self._seleccionar_rotacion()

    def _construir_alumnos(self):
        lista=ttk.Treeview(self.alumnos,columns=("nombre","correo","area","tipo"),show="headings")
        for c,t in zip(("nombre","correo","area","tipo"),("Alumno","Correo","Área","Tipo de práctica")):lista.heading(c,text=t);lista.column(c,width=150)
        lista.pack(fill="both",expand=True); formulario=ttk.Frame(self.alumnos,padding=8);formulario.pack(fill="x")
        valores={k:tk.StringVar() for k in ("correo","area","tipo")}
        for i,(k,variable) in enumerate(valores.items()):
            ttk.Label(formulario,text=k.title()).grid(row=0,column=i,sticky="w")
            (ttk.Combobox(formulario,textvariable=variable,values=("Preclínica","Internado","Práctica clínica","Otra"),state="normal") if k=="tipo" else ttk.Entry(formulario,textvariable=variable)).grid(row=1,column=i,sticky="ew",padx=(0,8));formulario.columnconfigure(i,weight=1)
        def cargar():
            for i in lista.get_children():lista.delete(i)
            for k,a in self.espacio.maestro().items():lista.insert("", "end",iid=k,values=(a["nombre_original"],a["correo"],a["area"],a["tipo"] or "Sin definir"))
        def seleccionar(e):
            if lista.selection():
                a=self.espacio.maestro()[lista.selection()[0]]
                for k,v in valores.items():v.set(a[k])
        def guardar():
            if not lista.selection():return
            self.espacio.actualizar_alumno(lista.selection()[0],*(valores[k].get() for k in ("correo","area","tipo")));self.al_guardar();cargar()
        lista.bind("<<TreeviewSelect>>",seleccionar)
        ttk.Button(formulario,text="Guardar alumno",style="Accent.TButton",command=guardar).grid(row=1,column=3)
        cargar()

    def _construir_tutores(self):
        lista=ttk.Treeview(self.tutores,columns=("campo","tutor","correo","origen"),show="headings")
        for c,t in zip(("campo","tutor","correo","origen"),("Campo","Tutor","Correo elegido","Origen")):lista.heading(c,text=t);lista.column(c,width=150)
        lista.pack(fill="both",expand=True);formulario=ttk.Frame(self.tutores,padding=8);formulario.pack(fill="x")
        valores={k:tk.StringVar() for k in ("tutor","correo","contacto")}
        for i,(k,variable) in enumerate(valores.items()):
            ttk.Label(formulario,text=k.title()).grid(row=0,column=i,sticky="w")
            ttk.Entry(formulario,textvariable=variable).grid(row=1,column=i,sticky="ew",padx=(0,8));formulario.columnconfigure(i,weight=1)
        def cargar():
            for i in lista.get_children():lista.delete(i)
            for i,t in enumerate(self.espacio.tutores()):lista.insert("","end",iid=str(i),values=(t["campo"],t["tutor"],t["correo_tutor"],t["correo_tutor_origen"]))
        def seleccionar(e):
            if lista.selection():
                t=self.espacio.tutores()[int(lista.selection()[0])]
                valores["tutor"].set(t["tutor_texto"]);valores["correo"].set(t["correo_tutor_texto"]);valores["contacto"].set(t["contacto"])
        def guardar():
            if not lista.selection():return
            self.espacio.actualizar_tutor(int(lista.selection()[0]),*(valores[k].get() for k in ("tutor","correo","contacto")));self.al_guardar();cargar()
        lista.bind("<<TreeviewSelect>>",seleccionar)
        ttk.Button(formulario,text="Guardar tutor",style="Accent.TButton",command=guardar).grid(row=1,column=3)
        cargar()
