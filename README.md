# Church Dashboard (Node.js)

A focused, self-hosted church operations interface for:

- People management (names, numbers, birthdays, notes)
- Gracely-style person profile layout (tabs + cards + quick actions)
- Follow-ups and visit logging per person
- Household linking (spouse, parent, child relationships)
- Global follow-up queue
- CSV and Excel people import (XLS/XLSX export migration)
- Membership type classification (Prospect, Member, Voting Member)
- Integrated attendance metrics module (yearly chart, add/edit data, year-based records)
- One-click import from existing pessoas attendance app
- Yearly calendar planning
- Calendar birthday overlay toggle
- Registration forms (starter level)
- Church settings (contact + base map location)
- Visitation territory board (folders, draw/claim/complete, checklist + mobile location claim)
- Map base location configured from church settings (address or coordinates)

## Stack

- Node.js + Express
- EJS server-rendered UI
- Tabler UI kit (open source admin framework via CDN)
- Persistence:
  - MySQL-backed JSON state when `DB_HOST/DB_NAME/DB_USER/DB_PASSWORD` env vars are set
  - File fallback (`data/data.json`) when DB vars are not set
- csv-parse + xlsx + multer (CSV/Excel import parser and upload)
- FullCalendar (calendar UI)
- Leaflet + Leaflet.draw (visitation territory mapping)

## Local run

```bash
npm install
npm run dev
```

Open `http://localhost:3000`.

## Environment variables

- `PORT` (default `3000`)
- `METRICS_APP_URL` (optional): URL to your pessoas app for one-time attendance import
- `ATTENDANCE_APP_URL` (optional fallback): legacy metrics URL if `METRICS_APP_URL` is unset
- `PESSOAS_APP_URL` (optional): explicit pessoas app URL (preferred for import)
- `PESSOAS_APP_PASSWORD` (optional): password for pessoas app import
  - Compatibility aliases also accepted: `LEGACY_APP_PASSWORD`, `ATTENDANCE_APP_PASSWORD`, `ADMIN_PASSWORD`, `CRM_ADMIN_PASSWORD`
- `APP_SECRET` (recommended): session secret for login cookies
- `CRM_ADMIN_PASSWORD` (recommended): enables login protection for all CRM routes except `/register/*`
  - Church Settings page is admin-only when auth is enabled
  - Compatibility aliases also accepted: `ADMIN_PASSWORD`, `APP_PASSWORD`, `PASSWORD`
- `CRM_USER_PASSWORD` (optional): enables a non-admin login role (cannot access Church Settings)
- `DB_HOST` (optional): MySQL host
- `DB_PORT` (optional, default `3306`): MySQL port
- `DB_NAME` (optional): MySQL database
- `DB_USER` (optional): MySQL user
- `DB_PASSWORD` (optional): MySQL password

## Hostinger deployment (Node.js Apps)

1. Push this project to GitHub.
2. In hPanel choose `Websites -> Add Website -> Node.js Apps`.
3. Import Git repository.
4. For framework type, `Express.js` or `Other` both work.
5. Build command: `npm install`
6. Start/entry file: `server.js`
7. Deploy.

If using `METRICS_APP_URL` (or `ATTENDANCE_APP_URL`), `PESSOAS_APP_PASSWORD`, DB vars, or login vars, set them in Node.js app environment variables in hPanel.

## Data backup

Primary data is in:

- `data/data.json`

Back this file up regularly.

## Chamada da EBD

- No hPanel, nas variáveis de ambiente do aplicativo Node.js do CRM, adicione
  `CRM_VOLUNTEER_PASSWORD` com uma senha própria para o acesso de voluntário,
  diferente das senhas de administrador e de usuário. A função segue o modelo
  atual de senhas por função do CRM. O usuário de voluntário é `ajuda` por
  padrão e pode ser alterado com `CRM_VOLUNTEER_USERNAME`. Entregue o usuário
  e a senha à pessoa que vai registrar a presença. Se ela já estiver conectada com outra função, deve
  sair antes de entrar com a senha de voluntário.
- No celular, abra [Chamada da EBD](https://crm.meuibbv.com/presenca).
  Em **Data**, o voluntário pode escolher o domingo da chamada e registrar
  presenças ou ajustar a contagem de um domingo anterior. A tela abre no
  domingo mais recente, no horário de Porto Velho. A lista inclui
  automaticamente **Membro** e **Membro Votante**.
  Para incluir outras pessoas, use a tag `EBD` no cadastro ou adicione a tag
  a vários nomes em **People → Bulk Update → Add Tag**.
- Em **Presentes sem marcação por nome**, conte visitantes, crianças ou outras
  pessoas que não foram marcadas na lista. Salve a quantidade de pessoas desse
  grupo. O total da EBD soma a contagem às marcações nominais.
- Para lançar presenças de um domingo anterior, entre no CRM como administrador
  com a senha habitual, abra **Chamada da EBD** no cabeçalho e escolha **EBD**
  e a data. O relatório **Metrics → Presença por pessoa** também tem o link
  **Registrar presença nesta data** para a EBD. A lista usa os cadastros
  disponíveis para a data e preserva
  o registro de quem foi marcado mesmo se o cadastro for removido depois.
  Se houver um total lançado ou importado para aquele culto, o gráfico usa
  esse total. Nos demais cultos, usa as marcações por nome mais a contagem
  de presentes sem marcação, quando disponível.
