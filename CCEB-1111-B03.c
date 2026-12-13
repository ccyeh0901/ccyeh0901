#include <stdio.h>
#include <string.h>

/*
 * CCEB-1111-B03 整數反印
 *
 * 讀入整數（可多筆，讀到 EOF），保留符號，把絕對值的十進位數字反轉後，
 * 以數值形式印出（反轉後的前導零不輸出）。
 *
 * 以字串處理，避免 long long 取絕對值溢位，以及反轉後超過 long long 範圍。
 */

static void print_reversed(const char *token) {
    int start = 0;
    int negative = 0;
    int len = (int)strlen(token);

    if (token[0] == '-') {
        negative = 1;
        start = 1;
    } else if (token[0] == '+') {
        start = 1;
    }

    /* 整數值的前導零不屬於位數，例如 00120 視為 120。 */
    while (start < len - 1 && token[start] == '0') {
        start++;
    }

    int nonzero = 0;
    for (int i = start; i < len; i++) {
        if (token[i] != '0') {
            nonzero = 1;
            break;
        }
    }
    if (!nonzero) {
        printf("0\n");
        return;
    }

    /* 原數尾端的 0 反轉後會變成前導零，數值輸出時略過。 */
    int end = len - 1;
    while (end > start && token[end] == '0') {
        end--;
    }

    if (negative) {
        putchar('-');
    }
    for (int i = end; i >= start; i--) {
        putchar(token[i]);
    }
    putchar('\n');
}

int main(void) {
    char token[256];
    while (scanf("%255s", token) == 1) {
        print_reversed(token);
    }
    return 0;
}
