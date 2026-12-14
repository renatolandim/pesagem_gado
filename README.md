# Pesagem do Gado

App Android para registrar pesagens do gado no curral (offline).

## Como instalar / atualizar no celular

1. No celular, abra **Releases** desta página (ou o link `.../releases/latest`).
2. Baixe o arquivo `PesagemGado-vX.Y.Z.apk`.
3. Abra o arquivo. Na primeira vez o Android pede para permitir "instalar apps desconhecidos" do navegador/app que abriu o arquivo.
4. Para atualizar, repita o processo: o app é substituído e **os dados são mantidos**.

> Atenção: os dados ficam só no celular. Desinstalar o app ou "limpar dados" apaga tudo.
> Exporte cada pesagem ao encerrar.

## Como funciona a compilação

A cada alteração enviada para `main`, o GitHub Actions (`.github/workflows/android.yml`)
compila o APK e publica em Releases. O APK é assinado com a chave guardada nos secrets
`KEYSTORE_BASE64` e `KEYSTORE_PASSWORD`. **Todas as versões precisam da mesma chave** —
se a chave for perdida, não será possível atualizar o app sem desinstalar (e perder os dados).

## Estrutura

- `www/` — o app (HTML/CSS/JS, sem servidor; dados no próprio celular)
- `android/` — projeto Android gerado pelo Capacitor
- Arroba = 30 kg; aviso de peso fora de 20–900 kg (constantes no início de `www/app.js`)
