# Publicar el proyecto en GitHub

**Ya publicado:** https://github.com/LuisibrosGD/monitor-siniestros-alertas (repositorio público).

Pasos para subir el proyecto tú mismo. Nada se publica sin que ejecutes estos comandos.

## 1. Crear el repositorio en github.com

1. Entra a [github.com](https://github.com) e inicia sesión.
2. Clic en **+ → New repository**.
3. Nombre sugerido: `monitor-siniestros-alertas`.
4. Déjalo **público** (para que reclutadores lo vean) y **no** marques *Add a README*, *.gitignore* ni *license* (ya existen en la carpeta).
5. Clic en **Create repository** y copia la URL (algo como `https://github.com/TU_USUARIO/monitor-siniestros-alertas.git`).

## 2. Subir la carpeta desde tu PC

Abre PowerShell dentro de la carpeta del proyecto y ejecuta, un comando a la vez:

```powershell
git init
```

```powershell
git add .
```

```powershell
git commit -m "Monitor de siniestros con alertas automáticas"
```

```powershell
git branch -M main
```

```powershell
git remote add origin https://github.com/TU_USUARIO/monitor-siniestros-alertas.git
```

```powershell
git push -u origin main
```

> Reemplaza `TU_USUARIO` por tu usuario de GitHub. La primera vez, GitHub pedirá iniciar sesión.
> Si `git` no está instalado, descárgalo desde [git-scm.com](https://git-scm.com).

Antes de `git add .`, revisa con `git status` que no aparezcan archivos de `salidas/`, la copia `Monitor_Siniestros_demo.xlsx` ni `localSettings.json`: el `.gitignore` ya los excluye.

## 3. Poner el link en el CV y LinkedIn

- **CV:** en la sección de proyectos, agrega el nombre del proyecto y el link del repositorio, por ejemplo:
  > **Monitor de siniestros con alertas automáticas** (Excel, Power BI, Power Automate). Caso aplicado al sector seguros con datos simulados. github.com/TU_USUARIO/monitor-siniestros-alertas
- **LinkedIn:** en la sección **Experiencia** o **Proyectos** (botón *Agregar sección → Proyectos*), pon el título, una descripción de 2 o 3 líneas con el resultado (por ejemplo: "20 casos fuera de SLA detectados con alerta automática") y el link. También puedes publicar una captura del dashboard con el enlace al repositorio.
- En ambos casos aclara que los datos son **simulados**: así el proyecto se entiende como caso de práctica y no como trabajo en una aseguradora real.
