---
title: 特定バージョンでOfficeのユーザーがサインアウトされる事象について
date: '2026-12-14'
lastupdate: '2026-12-16'
tags:
  - サインイン、認証
id: cmxmluo0300ao3kkjdzag2lwk
---

<span style="color:#ff0000">**2026/12/15 Update**</span>  
<span style="color:#339966">「恒久対処について」を更新しました。</span>  

<span style="color:#ff0000">**2026/12/16 Update**</span>  
<span style="color:#339966">「発生条件について」「暫定回避策について」を更新しました。</span>  

こんにちは、Office サポートチームです。 
本記事では、特定バージョンで Office ユーザーがサインアウトされる事象について説明します。

<br>

## 事象
Microsoft 365 Apps において、サインイン済みの状態であっても、起動時に再度サインインが要求される場合があります。

具体的には、以下のような事象が発生する可能性があります。

- Office アプリケーションを起動した際に、ユーザーがサインアウトされておりサインインが要求される
- 一度サインインしても、サインイン状態が維持されない
- Office アプリケーションを再起動すると、再度サインインが要求される

![](sampleerror.png)

<br>

## 発生条件について

1) 2026/12 までに公開された Microsoft 365 Apps のバージョン 2608 から 2611 をご利用されている
参考 : [Microsoft 365 Apps の更新履歴 (日付別の一覧)](https://learn.microsoft.com/ja-jp/officeupdates/update-history-microsoft365-apps-by-date)

~~2) `%LOCALAPPDATA%\Microsoft\OneAuth\accounts` に、拡張子 .tmp のファイルが存在する~~
　<span style="color:#ff0000"> 拡張子 .tmp の存在有無のみには依存しないため訂正 </span>




<br>

## 暫定回避策について

**`%LOCALAPPDATA%\Microsoft\OneAuth\accounts` に、拡張子 .tmp のファイルが存在するかをご確認ください**


■ 拡張子 .tmp のファイルが存在する場合

本事象が発生した場合、以下のキャッシュを削除する対処をご実施いただき、必要に応じて再度サインインをお願いいたします。
**ただし、バージョン 2610、2611 の場合、後に事象が再発する可能性がございますため、恒久対処をお待ちいただけますと幸いです。**

- **手順 (UI から実施する場合)**
1. `%LOCALAPPDATA%\Microsoft\OneAuth\accounts` に移動し、拡張子 .tmp のファイルを全て削除して下さい。

- **手順 (コマンドで実施する場合)**
1. コマンドプロンプトを起動します。
※ ログオンユーザーの権限で起動してください。管理者権限は不要です。
※ UAC プロンプトで他の管理者ユーザーの UAC を入力すると、正しくキャッシュが削除出来ません。

2. 以下のコマンドを実施します。
```
del /f /q "%LOCALAPPDATA%\Microsoft\OneAuth\accounts\*.tmp"
```

<br>

■ 拡張子 .tmp のファイルが存在しない場合
[Officeのサインインのトラブルシュートについて](https://officesupportjp.github.io/blog/clla7sav30001akkj8j1m1u3f/) の対処をご実施ください。


<br>

## 恒久対処について
~~現在、弊社開発部門にて本事象への対処を進めており、2027/1 の公開に向けて対応を行っております。~~
~~修正プログラムの提供状況など、追加でご案内できる情報が確認されましたら、本記事を更新する予定です。~~

<span style="color:#ff0000"> 現在、本事象は</span> [MO1588495](https://admin.cloud.microsoft/?source=applauncher#/servicehealth/:/alerts/MO1588495) <span style="color:#ff0000">として対応を行っております。対応完了次第、本 Blog も更新予定ですが、
最新情報は Microsoft 365 管理センター - サービス正常性より、</span>[MO1588495](https://admin.cloud.microsoft/?source=applauncher#/servicehealth/:/alerts/MO1588495) <span style="color:#ff0000">をご確認ください。
</span>

今回の投稿は以上です。

<br>

<span style="color:#ff0000">**2026/12/14  Update**</span>  
<span style="color:#339966">発生条件を整理しました</span>
<span style="color:#ff0000">**2026/12/15  Update**</span>  
<span style="color:#339966">恒久対処を更新しました</span>
<span style="color:#ff0000">**2026/12/16 Update**</span>  
<span style="color:#339966">発生条件、暫定回避策を更新しました。</span>  

**本情報の内容 (添付文書、リンク先などを含む) は、作成日時点でのものであり、予告なく変更される場合があります。**
