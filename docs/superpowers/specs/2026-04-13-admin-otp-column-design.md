---
title: Admin Panel — Colonna OTP per Visitatori Iscritti
date: 2026-04-13
status: implemented
---

# Admin Panel — Colonna OTP per Visitatori Iscritti

## Problema

Quando un visitatore arriva al kiosk e avvia il flusso Email/SMS OTP, riceve un codice a 6 cifre via email o SMS. Se non riesce ad accedere alla propria mail o al telefono, non può completare l'ingresso. L'admin non aveva modo di vedere il codice generato e di comunicarglielo.

## Soluzione

Salvare l'OTP generato nel campo `otp` (Number) della lista Visitatori su SharePoint al momento della generazione, e cancellarlo dopo la verifica riuscita. Il pannello Admin — tab "Visitatori iscritti" — mostra una colonna OTP che l'admin può leggere e comunicare al visitatore.

## Architettura

### Ciclo di vita dell'OTP

```
Visitatore clicca Ingresso/Uscita (modalità EMAIL)
  → handleSendCode (KioskMain.tsx)
      1. Genera OTP (6 cifre, Math.random)
      2. Salva OTP su SharePoint: PATCH fields.otp = <codice>  ← NUOVO
      3. Invia OTP via PowerAutomate (email o SMS)
      4. Mostra form di inserimento OTP al visitatore

Admin apre tab "Visitatori iscritti" (o fa Sync)
  → Vede la colonna OTP con il badge arancione per il visitatore in attesa

Visitatore inserisce il codice corretto
  → handleVerifyCode (KioskMain.tsx)
      1. Confronta otpInput con generatedOtp (stato React)
      2. Registra accesso su SharePoint (lista Accessi)
      3. Cancella OTP da SharePoint: PATCH fields.otp = null  ← NUOVO
      4. Mostra conferma
```

### File modificati

| File | Modifica |
|---|---|
| `src/services/sharepointService.ts` | `Visitatore.otp?: number \| null`, `defaultColumnMap["otp"]`, `desiredFields["otp"]`, `normalizeVisitatoreItem` mappa `otp`, nuovo metodo `saveOtp(itemId, otp)` |
| `src/components/KioskMain.tsx` | `handleSendCode`: chiama `saveOtp(itemId, code)` fire-and-forget; `handleVerifyCode`: chiama `saveOtp(itemId, null)` fire-and-forget dopo accesso registrato |
| `src/components/SharePointTest.tsx` | Nuova colonna "OTP" in tabella: badge arancione se presente, `—` se assente |

### Metodo `saveOtp`

```typescript
async saveOtp(itemId: string, otp: string | null): Promise<void>
```

Fa una PATCH diretta al campo interno mappato per `otp`, passando il numero intero o `null` per cancellare. Bypassa `mapVisitatoreToInternal` perché quella funzione salta i valori `null`.

### UX Admin

- Campo OTP vuoto (`—` grigio): nessuna sessione OTP attiva per quel visitatore
- Badge arancione monospace (`123456`): OTP attivo, generato e in attesa di verifica

### Resilienza

Le chiamate `saveOtp` sono **fire-and-forget**: un errore SP non blocca né la generazione dell'OTP né la registrazione dell'accesso. In caso di fallimento, un `console.warn` traccia il problema.

## Prerequisiti SharePoint

- Colonna `otp` di tipo **Numero** con nome interno `otp` già aggiunta alla lista Visitatori.

## Test

Vedi sezione "Come testare" nella comunicazione al team.
