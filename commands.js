/* Outlook Keyword Guard: no message data is transmitted or stored. */
(function () {
    'use strict';

    // MOTS ET EXPRESSIONS INTERDITS
    const BLOCKED_WORDS = [
        'croissant',
        'pain au chocolat',
        'chocolatine'
    ];

    // Nombre maximal de modifications autorisées
    const MAX_DISTANCE = 2;

    function getAsync(field) {
        return new Promise((resolve, reject) => {
            field.getAsync(function (r) {
                if (r.status === Office.AsyncResultStatus.Succeeded)
                    resolve(r.value || '');
                else
                    reject(new Error('Impossible de lire le contenu Outlook'));
            });
        });
    }

    function normalize(s) {
        return String(s)
            .normalize('NFD')
            .replace(/[\u0300-\u036f]/g, '')
            .toLocaleLowerCase('fr');
    }

    // Calcule la distance entre deux mots
    function levenshtein(a, b) {
        const dp = Array.from(
            { length: a.length + 1 },
            () => Array(b.length + 1).fill(0)
        );

        for (let i = 0; i <= a.length; i++) dp[i][0] = i;
        for (let j = 0; j <= b.length; j++) dp[0][j] = j;

        for (let i = 1; i <= a.length; i++) {
            for (let j = 1; j <= b.length; j++) {
                dp[i][j] = Math.min(
                    dp[i - 1][j] + 1,
                    dp[i][j - 1] + 1,
                    dp[i - 1][j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1)
                );
            }
        }

        return dp[a.length][b.length];
    }

    // Vérifie si un mot ressemble à un mot interdit
    function isSimilar(word, blocked) {
        const distance = blocked.length >= 7 ? MAX_DISTANCE : 1;

        return levenshtein(word, blocked) <= distance;
    }

    // Recherche les mots interdits et leurs variantes
    function findBlockedWord(content) {
        const words = normalize(content)
            .match(/[a-z0-9]+/g) || [];

        for (const blocked of BLOCKED_WORDS) {
            const target = normalize(blocked).split(/\s+/);

            for (let i = 0; i <= words.length - target.length; i++) {
                let match = true;

                for (let j = 0; j < target.length; j++) {
                    if (!isSimilar(words[i + j], target[j])) {
                        match = false;
                        break;
                    }
                }

                if (match) return blocked;
            }
        }

        return null;
    }

    async function checkBeforeSend(event) {
        try {
            const item = Office.context.mailbox.item;

            const [subject, body] = await Promise.all([
                getAsync(item.subject),
                new Promise((resolve, reject) =>
                    item.body.getAsync(Office.CoercionType.Text, r => {
                        if (r.status === Office.AsyncResultStatus.Succeeded)
                            resolve(r.value || '');
                        else
                            reject(new Error('Impossible de lire le corps'));
                    })
                )
            ]);

            const content = subject + '\n' + body;
            const match = findBlockedWord(content);

            if (match) {
                event.completed({
                    allowEvent: false,
                    errorMessage: 'Bien essayé petit con'
                });
            } else {
                event.completed({ allowEvent: true });
            }

        } catch (err) {
            event.completed({
                allowEvent: false,
                errorMessage:
                    'Controle impossible : ' + err.message +
                    '. Envoi annule par precaution.'
            });
        }
    }

    Office.onReady(() => {
        Office.actions.associate('checkBeforeSend', checkBeforeSend);
    });

})();
