#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
Парсер отзывов ПСБ именно об обслуживании в чатах (с декабря 2026 и далее).

Использует отдельную SQLite-базу и отдельный Excel-файл. В статистику попадают
только отзывы, где предмет оценки — качество чат-обслуживания или самостоятельная
консультация. Если чат только упомянут в истории проблемы с банковским продуктом,
операцией, деньгами или офисом, такой отзыв исключается. Неоднозначные контакты
без ясной оценки выводятся на лист «Сомнительные».

Режим сайта (GitHub Actions): --site --out docs/chats
  кроме Excel пишет status.json для страницы «Отзывы по чатам». Чтобы не публиковать тексты
  чужих отзывов в открытом репозитории, в этом режиме тексты не сохраняются
  (добавьте --keep-text, если нужно иначе).

Запуск на macOS:
    python3 -m pip install playwright openpyxl
    python3 -m playwright install chromium
    python3 psb_chat_ratings_dec_onward.py --rescan

Полезные параметры:
    --start 2026-12             с какого месяца собирать отзывы (по умолчанию декабрь 2026)
    --end 2026-12-07             последняя дата (по умолчанию сегодня)
    --out "Оценки по чатам с декабря" папка для Excel-файла
    --db psb_chat_ratings_dec_onward.db отдельная тестовая база
    --rescan                    повторно проверить отзывы с --start
    --headed                    показать окно браузера

Парсер использует страницу banki.ru с фильтром учитываемых отзывов:
    ?is_countable=on
"""

import argparse
import math
import random
import re
import sqlite3
import sys
import time
from collections import defaultdict
from datetime import date, datetime
from pathlib import Path
from urllib.parse import urljoin
from zoneinfo import ZoneInfo

BASE = "https://www.banki.ru/services/responses/bank/promsvyazbank/"
DEFAULT_DB = "data/psb_chat_ratings.db"
XLSX_NAME = "psb_chat_ratings.xlsx"
NO_TEXT_NOTE = "(текст не сохраняется на сайте — откройте отзыв по ссылке)"

DATE_TIME_RE = re.compile(r"(\d{2}\.\d{2}\.\d{4}\s+\d{1,2}:\d{2})")
ISO_DATE_RE = re.compile(r"^20\d{2}-\d{2}-\d{2}T\d{2}:\d{2}:")

# Классификация: учитываем именно качество чат-обслуживания и консультации,
# но не переносим в рейтинг чатов любую претензию к банковскому продукту,
# если чат в отзыве был лишь каналом обращения.
DIRECT_CHAT_RE = re.compile(
    r"(?iu)(?<![а-яё])(?:онлайн[\s\u2010-\u2015-]*)?"
    r"чат(?:а|у|е|ом|ы|ов|ам|ами|ах)?(?![а-яё])"
)
APP_SUPPORT_RE = re.compile(
    r"(?iu)(?:поддержк[а-яё]*.{0,90}мобильн[а-яё]*\s+приложен[а-яё]*"
    r"|мобильн[а-яё]*\s+приложен[а-яё]*.{0,90}поддержк[а-яё]*)"
)
APP_WRITTEN_CONTACT_RE = re.compile(
    r"(?iu)(?:написал[аи]?|обратил[аи]?сь|обращал[аи]?сь|отправил[аи]?|"
    r"сообщил[аи]?|в\s+переписк[аеу]|переписк[а-яё]*|сообщени[ея]|"
    r"связал[аи]?сь|обратил[аи]?|обращен[а-яё]*)"
    r".{0,130}(?:поддержк|приложен)|(?:поддержк|приложен).{0,130}"
    r"(?:написал[аи]?|обратил[аи]?сь|обращал[аи]?сь|переписк[а-яё]*|сообщени[ея])"
)
TECH_APP_SUPPORT_RE = re.compile(
    r"(?iu)техническ[а-яё]*\s+поддержк[а-яё]*.{0,160}"
    r"через\s+мобильн[а-яё]*\s+приложен[а-яё]*"
)

AGENT_ROLE_RE = re.compile(
    r"(?iu)(?:оператор[а-яё]*|специалист[а-яё]*|сотрудниц?[а-яё]*|"
    r"консультант[а-яё]*|помощник[а-яё]*|бот(?:-помощник)?)"
)
AGENT_ACTION_RE = re.compile(
    r"(?iu)(?:подключил[а-яё]*|присоединил[а-яё]*|ответил[а-яё]*|"
    r"объяснил[а-яё]*|пояснил[а-яё]*|разъяснил[а-яё]*|подсказал[а-яё]*|"
    r"помог[а-яё]*|соединил[а-яё]*|проконсультировал[а-яё]*|направил[а-яё]*|"
    r"выслушал[а-яё]*|рассказал[а-яё]*|сообщил[а-яё]*|написал[а-яё]*|"
    r"уточнил[а-яё]*|подтвердил[а-яё]*|проверил[а-яё]*|перечислил[а-яё]*|"
    r"рассчитал[а-яё]*|сказал[а-яё]*|дала|дал|дали|скинул[а-яё]*|"
    r"прислал[а-яё]*|отправил[а-яё]*|предоставил[а-яё]*|сориентировал[а-яё]*|"
    r"показал[а-яё]*|вышел[а-яё]*\s+на\s+связь)"
)
USER_QUESTION_RE = re.compile(
    r"(?iu)(?:задал[аи]?\s+(?:свой\s+)?вопрос|спросил[аи]?|уточнил[аи]?|"
    r"поинтересовал[аи]?сь|хотел[аи]?\s+(?:узнать|уточнить|спросить|понять)|"
    r"мне\s+нужно\s+было\s+(?:узнать|уточнить|понять)|"
    r"хотела?\s+(?:узнать|уточнить|понять)|обратил[аи]?сь\s+(?:с вопросом|узнать|уточнить|спросить)|"
    r"нужно\s+было\s+(?:узнать|уточнить|понять)|интересовал[а-яё]*\s+вопрос|"
    r"был[ао]?\s+вопрос|какая?\s+(?:будет|должна)|подскажите|прошу\s+уточнить|"
    r"(?<![а-яё])не\s+(?:знал[аи]?|понимал[аи]?|понял[аи]?)\s*,?\s*(?:где|как)|"
    r"(?<![а-яё])не\s+мог[лаи]?\s+найти|(?<![а-яё])не\s+сообразил[аи]?\s*,?\s*где|"
    r"(?<![а-яё])не\s+сразу\s+понял[аи]?\s*,?\s*где|как\s+(?:скрыть|поменять|найти|открыть|сменить))"
)
AGENT_RESPONSE_RE = re.compile(
    r"(?iu)(?:ответил[а-яё]*|ответила|ответил|объяснил[а-яё]*|пояснил[а-яё]*|"
    r"разъяснил[а-яё]*|подсказал[а-яё]*|проконсультировал[а-яё]*|сообщил[а-яё]*|"
    r"рассказал[а-яё]*|написал[а-яё]*|уточнил[а-яё]*|подтвердил[а-яё]*|проверил[а-яё]*|"
    r"предоставил[а-яё]*\s+(?:информац|ответ)|дал[аи]?\s+(?:подробн[а-яё]*\s+)?ответ|"
    r"получил[а-яё]*\s+ответ|ответ\s+от\s+(?:оператор|специалист|сотрудник)|"
    r"мне\s+ответил[а-яё]*|мне\s+ответила|сказал[а-яё]*|сказала|сказали|"
    r"дала\s+(?:подробн[а-яё]*\s+)?инструкц|дал\s+(?:подробн[а-яё]*\s+)?инструкц|"
    r"скинул[а-яё]*\s+(?:четк[а-яё]*\s+)?(?:пошагов[а-яё]*\s+)?инструкц|"
    r"прислал[а-яё]*\s+инструкц|помог[а-яё]*\s+(?:разобраться|понять|решить)|"
    r"ответ\s+был|всё\s+подробно\s+разъяснил[а-яё]*)"
)
GUIDANCE_RE = re.compile(
    r"(?iu)(?:инструкц[а-яё]*|пошагов[а-яё]*|по\s+шагам|"
    r"нажать\s+(?:на|кнопку)|нажмите\s+(?:на|кнопку)|зайти\s+в|перейти\s+в|"
    r"выбрать\s+(?:раздел|пункт|кнопку)|открыть\s+(?:раздел|профиль|карту)|"
    r"как\s+(?:найти|открыть|сменить|изменить|настроить|скрыть|поменять)|"
    r"куда\s+нажать|где\s+находится|какие?\s+дальнейшие\s+действия|"
    r"куда\s+обратиться|порядок\s+действий|прямую\s+ссылку|ссылку\s+на\s+раздел)"
)

SERVICE_POSITIVE_RE = re.compile(
    r"(?iu)(?:понятн[а-яё]*|подробн[а-яё]*|четк[а-яё]*|ч[её]тк[а-яё]*|"
    r"вежлив[а-яё]*|корректн[а-яё]*|полезн[а-яё]*|компетентн[а-яё]*|"
    r"профессиональн[а-яё]*|оперативн[а-яё]*|быстро\s+(?:ответил|подключил|сориентировал)|"
    r"спасибо\s+(?:оператор|специалист|сотрудник|за\s+(?:помощь|консультац))|"
    r"благодар[а-яё]*|хорош(?:ая|ий|о)\s+(?:консультац|работа)|"
    r"помогли?\s+разобраться|всё\s+получилось|все\s+получилось|"
    r"теперь\s+(?:всё\s+)?понятно|вопрос\s+(?:решили|решен|решён|был\s+решен)|"
    r"качеств[а-яё]*\s+(?:консультац|обслуживан))"
)
SERVICE_NEGATIVE_RE = re.compile(
    r"(?iu)(?:груб[а-яё]*|хам[а-яё]*|оскорб[а-яё]*|некорректн[а-яё]*|"
    r"некомпетентн[а-яё]*|бесполезн[а-яё]*|отписк[а-яё]*|шаблонн[а-яё]*\s+ответ|"
    r"игнорир[а-яё]*|(?<![а-яё])не\s+отвечал[аи]?|(?<![а-яё])не\s+ответил[аи]?|(?<![а-яё])не\s+объяснил[аи]?|"
    r"(?<![а-яё])не\s+понял[аи]?\s+(?:вопрос|суть)|ответ\s+(?:(?<![а-яё])не\s+по\s+существу|(?<![а-яё])не\s+на\s+вопрос)|"
    r"долго\s+(?:ждал[аи]?|ожидал[аи]?|(?<![а-яё])не\s+мог[лаи]?\s+дождаться)|"
    r"(?<![а-яё])не\s+дождал[аи]?сь\s+(?:ответа|оператора)|переводят?\s+по\s+кругу|"
    r"пришлось\s+(?:долго\s+)?ждать|бот\s+(?<![а-яё])не\s+(?:понимает|отвечает|помогает)|"
    r"(?<![а-яё])не\s+могут?\s+помочь|помощи\s+никакой|(?<![а-яё])не\s+решил[аи]?\s+вопрос|"
    r"неверн[а-яё]*\s+ответ|ошибочн[а-яё]*\s+(?:ответ|информац)|"
    r"противоречив[а-яё]*\s+ответ|ввел[аи]?\s+в\s+заблужден[а-яё]*|"
    r"дезинформац[а-яё]*|разн[а-яё]*\s+ответ[а-яё]*\s+от\s+поддержк)"
)
CHAT_ACCESS_ISSUE_RE = re.compile(
    r"(?iu)(?:чат.{0,100}(?:(?<![а-яё])не\s+работает|(?<![а-яё])не\s+открыва|недоступен|завис|закрылся)|"
    r"(?<![а-яё])не\s+могу.{0,70}(?:попасть|подключиться|открыть).{0,70}чат)"
)
DETAILED_EXPLANATION_RE = re.compile(
    r"(?iu)(?:(?:подробн[а-яё]*|понятн[а-яё]*|четк[а-яё]*|исчерпывающ[а-яё]*)"
    r".{0,90}(?:объяснил[а-яё]*|разъяснил[а-яё]*|пояснил[а-яё]*|ответ|консультац)|"
    r"(?:объяснил[а-яё]*|разъяснил[а-яё]*|пояснил[а-яё]*).{0,100}"
    r"(?:причин[а-яё]*|почему|по какой причине|услови[а-яё]*|порядок|"
    r"срок[а-яё]*|когда будет начислен|как начисля[а-яё]*|из-за чего)|"
    r"ответил[а-яё]*\s+на\s+(?:все\s+)?вопрос[а-яё]*|помог[а-яё]*\s+разобраться|"
    r"исчерпывающ[а-яё]*\s+ответ)"
)

# Явно нечатовые письменные каналы. Упоминание того, что в приложении есть
# только чат, не меняет фактический канал: если клиент отправлял форму/обращение
# через интернет-банк, такой отзыв не относится к чат-поддержке.
FORMAL_WRITTEN_CHANNEL_RE = re.compile(
    r"(?iu)(?:через\s+форму\s+обратн[а-яё]*\s+связи|форма\s+[«\"']?обращени[ея]\s+в\s+банк|"
    r"через\s+форму\s+[«\"']?обращени[ея]\s+в\s+банк|"
    r"через\s+интернет[ -]?банк.{0,140}(?:форм[а-яё]*|обращени[ея]|претензи[а-яё]*)|"
    r"(?:форм[а-яё]*|обращени[ея]|претензи[а-яё]*).{0,140}через\s+интернет[ -]?банк|"
    r"официальн[а-яё]*\s+обращени[ея]\s+(?:в\s+банк|через\s+интернет))"
)

# Для отрицательного отбора важна основная причина отзыва, а не любое слово
# «чат». Эти правила ловят отдельные классы банковских/партнёрских проблем.
PARTNER_SERVICE_PRIMARY_RE = re.compile(
    r"(?iu)(?:чек[ -]?скан|check\s*scan|сервис[а-яё]*\s+партнер|партнерск[а-яё]*\s+сервис|"
    r"партнер[а-яё]*.{0,100}(?:кешб[эе]к|кэшб[эе]к|активац[а-яё]*|подтвержден[а-яё]*)|"
    r"(?:кешб[эе]к|кэшб[эе]к).{0,160}(?:чек[ -]?скан|партнер|партнёр|внешн[а-яё]*\s+сервис)|"
    r"ждет\s+подтвержден[а-яё]*\s+от\s+банка|жд[её]т\s+подтвержден[а-яё]*\s+от\s+банка)"
)

CARD_FEE_TERMS_PRIMARY_RE = re.compile(
    r"(?iu)(?:"
    r"(?:комисс[а-яё]*|процент[а-яё]*).{0,150}(?:(?<![а-яё])не\s+(?:указа|сообщ|предупред)|неожидан|в\s+[345]\s+раз|в\s+несколько\s+раз|необоснован)|"
    r"(?<![а-яё])не\s+(?:указа|сообщ|предупред).{0,100}(?:комисс[а-яё]*|плат[а-яё]*)|"
    r"перевод.{0,100}(?<![а-яё])не\s+входит.{0,80}льготн[а-яё]*\s+период|"
    r"(?:льготн[а-яё]*\s+период|услови[а-яё]*\s+кредитн[а-яё]*\s+карт[а-яё]*).{0,180}(?:комисс[а-яё]*|перевод|процент[а-яё]*)|"
    r"оплат[а-яё]*\s+по\s+(?:qr|куар).{0,180}(?:комисс[а-яё]*|перевод)|"
    r"комисс[а-яё]*.{0,150}(?:кредитн[а-яё]*\s+карт[а-яё]*|оплат[а-яё]*\s+по\s+(?:qr|куар))"
    r")"
)

TRANSFER_STATUS_PRIMARY_RE = re.compile(
    r"(?iu)(?:(?:перевод|плат[её]ж|операци[а-яё]*).{0,140}(?:(?<![а-яё])не\s+дош[её]л|(?<![а-яё])не\s+поступил|в\s+обработк[е]|завис|(?<![а-яё])не\s+зачислен)|"
    r"(?:(?<![а-яё])не\s+дош[её]л|(?<![а-яё])не\s+поступил|в\s+обработк[е]|завис).{0,120}(?:перевод|плат[её]ж|получател[а-яё]*))"
)

# Доминантные темы, которые не относятся к оценке чата. Если одна из них есть,
# сам факт переписки с поддержкой не превращает отзыв в отзыв о чатах.
NON_CHAT_PRIMARY_PATTERNS = [
    (re.compile(r"(?iu)(?:банкомат.{0,180}(?:забрал|удержал|(?<![а-яё])не\s+вернул|(?<![а-яё])не\s+выдал|(?<![а-яё])не\s+зачислил|(?<![а-яё])не\s+пополнил|сбой)|(?:купюр[а-яё]*|наличн[а-яё]*).{0,100}(?:банкомат|(?<![а-яё])не\s+вернул|застрял))"), "основная проблема — операция в банкомате/удержание наличных"),
    (re.compile(r"(?iu)(?:(?:перевод|плат[её]ж|оплат[а-яё]*|операци[а-яё]*).{0,120}(?:(?<![а-яё])не\s+прош[её]л|(?<![а-яё])не\s+проходит|(?<![а-яё])не\s+дош[её]л|(?<![а-яё])не\s+поступил|в\s+обработк[е]|отклон[её]н|завис|(?<![а-яё])не\s+зачислен|(?<![а-яё])не\s+исполнен|ошибк[а-яё]*)|(?:(?<![а-яё])не\s+прош[её]л|(?<![а-яё])не\s+проходит|(?<![а-яё])не\s+дош[её]л|(?<![а-яё])не\s+поступил|в\s+обработк[е]|отклон[её]н|завис|(?<![а-яё])не\s+зачислен).{0,100}(?:перевод|плат[её]ж|оплат[а-яё]*|операци[а-яё]*)|списал[а-яё]*.{0,100}(?:деньг[а-яё]*|средств[а-яё]*).{0,100}(?:(?<![а-яё])не\s+зачисл|(?<![а-яё])не\s+вернул|(?<![а-яё])не\s+поступил))"), "основная проблема — неисполненная/отклонённая банковская операция или платёж"),
    (re.compile(r"(?iu)(?:карт[а-яё]*.{0,100}(?:заблокирован[а-яё]*|блокировк[а-яё]*|ограничен[а-яё]*)|(?:заблокировал[а-яё]*|блокировк[а-яё]*|ограничени[а-яё]*).{0,100}карт[а-яё]*|115\s*[-–]?\s*фз|удержива[ею]т.{0,80}(?:денежн[а-яё]*\s+средств|деньг)|заморозк[а-яё]*\s+(?:счет|сч[её]т)|(?<![а-яё])не\s+могу.{0,60}(?:вывести|забрать|получить).{0,60}(?:деньг|средств))"), "основная проблема — блокировка карты/счёта или удержание денег"),
    (re.compile(r"(?iu)(?:(?:процент[а-яё]*|к[еэ]шб[эе]к[а-яё]*|кэшбек[а-яё]*|бонус[а-яё]*|вознагражден[а-яё]*|балл[а-яё]*).{0,160}(?:(?<![а-яё])не\s+(?:начисл|выплат|выплач|поступ|приш|зачисл)|недоплат|(?<![а-яё])не\s+получ|задержк[а-яё]*)|(?<![а-яё])не\s+(?:начисл|выплат|выплач|поступ|приш|зачисл).{0,130}(?:процент[а-яё]*|к[еэ]шб[эе]к[а-яё]*|бонус[а-яё]*|вознагражден[а-яё]*|балл[а-яё]*))"), "основная проблема — неначисление/невыплата процентов, кешбэка или бонусов"),
    (re.compile(r"(?iu)(?:мсс\s*[-–]?\s*код|mcc\s*[-–]?\s*код|категори[а-яё]*\s+кешб[эе]к[а-яё]*|категори[а-яё]*\s+кэшб[эе]к[а-яё]*).{0,220}(?:(?<![а-яё])не\s+соответств|(?<![а-яё])не\s+совпад|ошибк[а-яё]*|неправильн[а-яё]*|ввод.{0,20}заблужден)"), "основная проблема — правила/отображение категории кешбэка и MCC"),
    (re.compile(r"(?iu)(?:профил[а-яё]*.{0,100}(?:задвоен|затроен|дублир|стар[а-яё]*\s+паспорт|(?<![а-яё])не\s+удален|удалить)|(?:задвоен|затроен|дублир).{0,100}профил[а-яё]*|персональн[а-яё]*\s+данн[а-яё]*.{0,120}(?:ошиб|(?<![а-яё])не\s+обнов|дубл))"), "основная проблема — банковский профиль/персональные данные"),
    (re.compile(r"(?iu)(?:справк[а-яё]*.{0,150}(?:операци[а-яё]*|списан[а-яё]*).{0,150}(?:отказ|(?<![а-яё])не\s+могут|(?<![а-яё])не\s+предостав|(?<![а-яё])не\s+выда)|(?:операци[а-яё]*|списан[а-яё]*).{0,150}справк[а-яё]*.{0,150}(?:отказ|(?<![а-яё])не\s+предостав|(?<![а-яё])не\s+выда)|списал[а-яё]*\s+деньг[а-яё]*\s+второй\s+раз|повторн[а-яё]*\s+списан[а-яё]*)"), "основная проблема — спорная операция/списание или отказ в банковском документе"),
    (re.compile(r"(?iu)(?:вклад[а-яё]*.{0,180}(?:(?<![а-яё])не\s+предупредил|(?<![а-яё])не\s+уведомил|пролонгирова|(?<![а-яё])не\s+закрыл|(?<![а-яё])не\s+вернул|(?<![а-яё])не\s+выплат)|(?:(?<![а-яё])не\s+предупредил|(?<![а-яё])не\s+уведомил).{0,160}(?:окончан[а-яё]*\s+вклад|закрыти[а-яё]*\s+вклад))"), "основная проблема — исполнение банком обязательств по вкладу/уведомлению"),
    (re.compile(r"(?iu)(?:карт[а-яё]*.{0,120}(?:(?<![а-яё])не\s+активирован[а-яё]*|(?<![а-яё])не\s+активир[а-яё]*|(?<![а-яё])не\s+отобража[а-яё]*|(?<![а-яё])не\s+появля[а-яё]*)|активац[а-яё]*\s+карт[а-яё]*.{0,160}(?:задерж|(?<![а-яё])не\s+произошл|(?<![а-яё])не\s+выполн|(?<![а-яё])не\s+переда)|акци[а-яё]*.{0,180}(?:(?<![а-яё])не\s+выполн|(?<![а-яё])не\s+получ|(?<![а-яё])не\s+выплат))"), "основная проблема — активация карты/исполнение условий акции"),
    (re.compile(r"(?iu)(?:в\s+офис[аеу]|в\s+отделени[иея]).{0,260}(?:нахам|груб|хамств|оскорб|пренебрежен|огрыз|неуваж|сотрудник.{0,80}(?:сказал|ответил|сообщил).{0,80}(?:зачем\s+вам|(?<![а-яё])не\s+имеет\s+смысла|(?<![а-яё])не\s+имеет\s+отношения))|(?:сотрудник|работник).{0,120}(?:офиса|отделения).{0,160}(?:груб|хам|нахам|пренебрежен|огрыз|неуваж)"), "основная претензия относится к сотрудникам/обслуживанию в офисе"),
    (TRANSFER_STATUS_PRIMARY_RE, "основная проблема — перевод/платёж не дошёл или завис в обработке"),
    (PARTNER_SERVICE_PRIMARY_RE, "основная проблема — партнёрский сервис/подтверждение акции, а чат только упомянут"),
    (CARD_FEE_TERMS_PRIMARY_RE, "основная проблема — комиссия, проценты или условия банковской операции/кредитной карты"),
    (re.compile(r"(?iu)(?:обращен[а-яё]*\s+в\s+цб|жалоб[а-яё]*\s+(?:в\s+)?(?:цб|центральн[а-яё]*\s+банк)|иск\s+в\s+суд|наруш[а-яё]*\s+(?:банком|банка).{0,100}(?:закон|срок|обязательств)|требую.{0,120}(?:выплат|вернуть|разблокир|доначисл))"), "отзыв посвящён спору с банком/исполнению обязательств"),
]

CHAT_SERVICE_FOCUS_RE = re.compile(
    r"(?iu)(?:работ[а-яё]*\s+(?:чата|чат[а-яё]*\s+поддержк[а-яё]*)|"
    r"чат[а-яё]*.{0,100}(?:(?<![а-яё])не\s+отвеча|игнорир|(?<![а-яё])не\s+работа|закрыва[а-яё]*\s+диалог|переводит.{0,30}на\s+бот)|"
    r"(?:бот|оператор[а-яё]*|сотрудник[а-яё]*\s+чата).{0,100}(?:(?<![а-яё])не\s+отвеча|игнорир|хам|груб|бесполез|некомпетент|шаблонн[а-яё]*\s+отписк)|"
    r"долго\s+ждал[аи]?\s+ответ[а-яё]*\s+в\s+чат[а-яё]*)"
)

OFFICE_MENTION_RE = re.compile(r"(?iu)(?:в\s+офис[аеу]|в\s+отделени[иея]|сотрудник[а-яё]*\s+офиса|сотрудник[а-яё]*\s+отделени)")
OFFICE_STAFF_RE = re.compile(r"(?iu)(?:сотрудник|работник|менеджер|специалист|руководител)[а-яё]*")
OFFICE_NEGATIVE_RE = re.compile(
    r"(?iu)(?:(?<![а-яё])не\s+помог|(?<![а-яё])не\s+объяснил|(?<![а-яё])не\s+рассказал|(?<![а-яё])не\s+в\s+курсе|груб|хам|"
    r"пренебреж|неуваж|оскорб|занимал[а-яё]*\s+своими\s+делами|"
    r"бил[а-яё]*\s+по\s+клавиатур|(?<![а-яё])не\s+хотел[а-яё]*\s+помог|"
    r"предложил[а-яё]*\s+(?:отсесть|(?<![а-яё])не\s+мешать)|огрыз|отказал[а-яё]*|"
    r"сказал[а-яё]*\s+что\s+(?:карта|клиент).{0,80}(?:(?<![а-яё])не\s+нуж|(?<![а-яё])не\s+имеет\s+смысла))"
)



def normalize_text(text):
    text = (text or "").replace("ё", "е").replace("Ё", "Е")
    text = text.replace("\xa0", " ").replace("\u200b", " ")
    return re.sub(r"[ \t]+", " ", text).strip()


def _chat_contexts(text, radius=1300):
    """Окна вокруг упоминаний чата; если явно названа поддержка приложения — весь отзыв."""
    matches = list(DIRECT_CHAT_RE.finditer(text))
    if not matches:
        return []
    windows = []
    for match in matches:
        left = max(0, match.start() - radius)
        right = min(len(text), match.end() + radius)
        windows.append(text[left:right])
    return windows


def classify_chat(review_text, title=""):
    """Строго считает отзывы, где предметом является работа чат-поддержки."""
    text = normalize_text(review_text).casefold()
    title = normalize_text(title).casefold()
    combined = f"{title}. {text}".strip()

    # Сначала определяем реальный канал. Само упоминание чата в отзыве,
    # отправленном через официальную форму/интернет-банк, не делает его чатом.
    if FORMAL_WRITTEN_CHANNEL_RE.search(combined):
        return "exclude", "использована официальная форма/обращение через интернет-банк, а не чат"

    direct_chat = bool(DIRECT_CHAT_RE.search(combined))
    app_support = bool(APP_SUPPORT_RE.search(combined) and APP_WRITTEN_CONTACT_RE.search(combined))
    tech_app_support = bool(TECH_APP_SUPPORT_RE.search(combined))
    has_channel = direct_chat or app_support or tech_app_support
    if not has_channel:
        return "exclude", "нет явного упоминания чата или письменной поддержки приложения"

    contexts = _chat_contexts(combined) if direct_chat else [combined]
    if not contexts:
        contexts = [combined]

    has_question = any(USER_QUESTION_RE.search(w) for w in contexts)
    has_answer = any(AGENT_RESPONSE_RE.search(w) for w in contexts)
    has_agent = any(AGENT_ROLE_RE.search(w) for w in contexts)
    has_guidance = any(GUIDANCE_RE.search(w) for w in contexts)
    positive_eval = any(SERVICE_POSITIVE_RE.search(w) for w in contexts)
    negative_eval = any(SERVICE_NEGATIVE_RE.search(w) for w in contexts)
    detailed_explanation = any(DETAILED_EXPLANATION_RE.search(w) for w in contexts)
    service_focus = bool(CHAT_SERVICE_FOCUS_RE.search(combined))
    access_issue = any(CHAT_ACCESS_ISSUE_RE.search(w) for w in contexts)

    # Содержательная консультация: у клиента был конкретный вопрос, специалист
    # дал ответ/инструкцию, а текст позволяет понять, что оценивается качество
    # этой консультации, а не только результат банковской операции.
    meaningful_consultation = bool(
        has_agent and (has_answer or has_guidance) and
        (has_guidance or detailed_explanation or positive_eval or negative_eval) and
        (has_question or detailed_explanation)
    )
    clear_service_evaluation = bool(
        service_focus or (has_agent and (positive_eval or negative_eval) and
                          (has_answer or has_guidance))
    )

    # Приоритет — самостоятельная проблема банка/продукта/операции. Некоторые
    # продуктовые темы всё же могут быть засчитаны, когда описана полноценная
    # консультация с конкретным ответом/инструкцией и оценкой работы специалиста.
    # Но жалобы на банкомат, зависший перевод, партнёрский сервис, комиссии,
    # офис или официальный канал остаются за пределами рейтинга чатов.
    for pattern, reason in NON_CHAT_PRIMARY_PATTERNS:
        if pattern.search(combined):
            never_override = (reason.startswith("основная претензия относится к сотрудникам")
                              or reason.startswith("отзыв посвящён спору"))
            chat_helped = (has_guidance or positive_eval or detailed_explanation) and not negative_eval
            can_count_as_consultation = bool(meaningful_consultation and chat_helped and not never_override)
            if can_count_as_consultation:
                continue
            return "exclude", reason

    if (OFFICE_MENTION_RE.search(combined) and OFFICE_STAFF_RE.search(combined)
            and OFFICE_NEGATIVE_RE.search(combined)):
        return "exclude", "основная претензия относится к поведению/компетентности сотрудников офиса"

    # Доступность чата учитывается только когда сам чат является проблемой,
    # а не побочной деталью истории о переводе, блокировке или другой операции.
    if access_issue:
        return "include", "самостоятельная проблема доступности или работы чата"
    if meaningful_consultation:
        return "include", "содержательная консультация: конкретный вопрос и полезный/оцениваемый ответ специалиста"
    if clear_service_evaluation:
        return "include", "отзыв непосредственно оценивает качество чат-обслуживания"

    weak_contact = bool(re.search(
        r"(?iu)(?:писал[аи]?|написал[аи]?|обратил[аи]?сь|обращал[аи]?сь|ответил[аи]?|"
        r"получил[аи]?\s+ответ|ждал[аи]?|ожидал[аи]?|переписк[а-яё]*|задал[аи]?\s+вопрос|"
        r"спросил[аи]?|поддержк[а-яё]*)", combined))
    if weak_contact:
        return "review", "контакт с поддержкой есть, но оценка именно чат-обслуживания не описана"
    return "exclude", "чат упомянут вскользь; отзыв не оценивает чат-обслуживание"

def parse_start(value):
    if not value:
        now = datetime.now(ZoneInfo("Europe/Moscow"))
        return date(now.year, now.month, 1)
    try:
        year, month = map(int, value.split("-"))
        return date(year, month, 1)
    except Exception as exc:
        raise argparse.ArgumentTypeError("Месяц нужно указать в формате ГГГГ-ММ, например 2026-12") from exc



def parse_end_date(value):
    if not value:
        return now_msk().date()
    try:
        return date.fromisoformat(value)
    except ValueError as exc:
        raise argparse.ArgumentTypeError("Дату нужно указать в формате ГГГГ-ММ-ДД") from exc

def month_start(d):
    return date(d.year, d.month, 1)


def now_msk():
    return datetime.now(ZoneInfo("Europe/Moscow"))


def db_connect(path):
    db_path = Path(path).expanduser()
    db_path.parent.mkdir(parents=True, exist_ok=True)
    con = sqlite3.connect(str(db_path))
    con.execute("""CREATE TABLE IF NOT EXISTS reviews (
        id INTEGER PRIMARY KEY,
        review_date TEXT NOT NULL,
        rating INTEGER NOT NULL,
        title TEXT,
        review_text TEXT,
        is_chat INTEGER NOT NULL DEFAULT 0,
        trigger_text TEXT,
        detail_loaded INTEGER NOT NULL DEFAULT 0,
        updated_at TEXT NOT NULL
    )""")
    columns = {row[1] for row in con.execute("PRAGMA table_info(reviews)")}
    if "decision" not in columns:
        con.execute("ALTER TABLE reviews ADD COLUMN decision TEXT NOT NULL DEFAULT 'exclude'")
        # Старые положительные решения сохраняем как include; остальные старые
        # решения требуют пересканирования, потому что прежняя логика была другой.
        con.execute("UPDATE reviews SET decision=CASE WHEN is_chat=1 THEN 'include' ELSE 'exclude' END")
    con.commit()
    return con


def fetch_list_page(page, url, tries=3):
    last_error = None
    for attempt in range(1, tries + 1):
        try:
            page.goto(url, wait_until="domcontentloaded", timeout=60000)
            try:
                page.wait_for_selector('[data-test="responses__response"]', state="attached", timeout=25000)
            except Exception:
                pass
            page.wait_for_timeout(900)
            return page.content()
        except Exception as exc:
            last_error = str(exc).splitlines()[0][:180]
            print(f"  Не удалось загрузить список, попытка {attempt}/{tries}: {last_error}")
            time.sleep(3)
    print(f"  Страница списка не загрузилась: {last_error}")
    return None


LIST_CARDS_JS = r"""() => {
  const cards = Array.from(document.querySelectorAll('[data-test="responses__response"]'));
  return cards.map(card => {
    const links = Array.from(card.querySelectorAll('a[href*="/response/"]'));
    const href = links.map(a => a.getAttribute('href') || '')
      .find(h => /\/response\/\d+/.test(h)) || '';
    const idMatch = href.match(/\/response\/(\d+)/);
    const ratingAttr = card.getAttribute('data-test-grade') || '';
    const ratingEl = card.querySelector('[class*="Grade__"], [data-test*="grade"]');
    const rating = Number(ratingAttr || (ratingEl && (ratingEl.getAttribute('value') || ratingEl.innerText)) || 0);
    const titleEl = card.querySelector('h3 a, a[data-test="link-text"]');
    const teaserEl = card.querySelector('[class*="StyledItemText"]');
    const spans = Array.from(card.querySelectorAll('span')).map(s => (s.innerText || '').trim());
    const dateText = spans.find(t => /^\d{2}\.\d{2}\.\d{4}\s+\d{1,2}:\d{2}$/.test(t)) || '';
    return {
      id: idMatch ? idMatch[1] : '',
      href,
      rating,
      title: titleEl ? titleEl.innerText.trim() : '',
      teaser: teaserEl ? teaserEl.innerText.trim() : card.innerText.trim(),
      date_text: dateText
    };
  }).filter(x => x.id && x.rating >= 1 && x.rating <= 5 && x.date_text);
}"""


def parse_listing_cards(page):
    raw = page.evaluate(LIST_CARDS_JS)
    result = []
    for item in raw:
        try:
            review_dt = datetime.strptime(item["date_text"], "%d.%m.%Y %H:%M")
            result.append({
                "id": str(item["id"]),
                "url": urljoin(BASE, item["href"]),
                "rating": int(item["rating"]),
                "title": normalize_text(item.get("title", "")),
                "teaser": normalize_text(item.get("teaser", "")),
                "review_date": review_dt.date(),
            })
        except (ValueError, TypeError, KeyError):
            continue
    return result


def extract_review_body(body_text):
    """Выделяет текст самого отзыва со страницы отдельного отзыва.
    Использует смысловые ориентиры страницы, а не изменчивые CSS-классы."""
    lines = [re.sub(r"\s+", " ", line).strip() for line in (body_text or "").splitlines()]
    lines = [line for line in lines if line]
    if not lines:
        return ""

    start = None
    for i in range(len(lines) - 1):
        if re.fullmatch(r"Оценка:?", lines[i], flags=re.I) and re.fullmatch(r"[1-5]", lines[i + 1]):
            start = i + 2
            break
    if start is None:
        # Резервный поиск, если сайт склеил подпись и значение в одну строку.
        for i, line in enumerate(lines):
            match = re.match(r"Оценка:?\s*([1-5])\s*$", line, flags=re.I)
            if match:
                start = i + 1
                break
    if start is None:
        return ""

    metadata = {
        "отзыв проверен", "документы прикреплены", "ответ банка",
        "зачтено", "не зачтено", "проблема решена", "проблема не решена",
    }
    while start < len(lines) and lines[start].casefold() in metadata:
        start += 1

    end = len(lines)
    # На странице ответа банка после текста отзыва идут логотип/название банка
    # и ISO-время официального ответа. Ищем эту пару, чтобы не захватить ответ банка.
    for i in range(start, len(lines) - 1):
        if lines[i].casefold() in {"псб", "банк псб", "промсвязьбанк"} and ISO_DATE_RE.match(lines[i + 1]):
            end = i
            break

    if end == len(lines):
        section_starts = {"помогите другим", "о банке", "народный рейтинг", "предложения компании"}
        for i in range(start, len(lines)):
            if lines[i].casefold() in section_starts:
                end = i
                break

    review = "\n".join(lines[start:end]).strip()
    # Убираем пустые/служебные хвосты, если верстка страницы отличается.
    return review


def fetch_review_text(detail_page, item):
    """Загружает полную страницу отзыва. Если текст не удалось извлечь,
    вернёт превью из списка и признак detail_loaded=False."""
    for attempt in range(1, 3):
        try:
            detail_page.goto(item["url"], wait_until="domcontentloaded", timeout=60000)
            try:
                detail_page.wait_for_selector("body", state="attached", timeout=10000)
            except Exception:
                pass
            detail_page.wait_for_timeout(500)
            body = detail_page.locator("body").inner_text(timeout=15000)
            full_text = extract_review_body(body)
            if len(full_text) >= 40:
                title = ""
                try:
                    title = normalize_text(detail_page.locator("h1").first.inner_text(timeout=2000))
                except Exception:
                    pass
                return full_text, (title or item["title"]), True
            # Сохраняем страницу для диагностики, но не считаем её полным текстом.
            if attempt == 2:
                Path(f"debug_detail_{item['id']}.txt").write_text(body, encoding="utf-8")
        except Exception as exc:
            if attempt == 2:
                print(f"  Не удалось открыть отзыв {item['id']}: {str(exc).splitlines()[0][:140]}")
        time.sleep(1.0)

    return item.get("teaser", ""), item.get("title", ""), False


def save_debug(page, page_no):
    try:
        Path(f"debug_chat_page_{page_no}.html").write_text(page.content(), encoding="utf-8")
        Path(f"debug_chat_page_{page_no}.txt").write_text(page.locator("body").inner_text(), encoding="utf-8")
        print(f"  Отладочные файлы сохранены: debug_chat_page_{page_no}.html/.txt")
    except Exception:
        pass


def scrape(con, cutoff, end_date, full=False, headed=False, keep_text=True):
    """Сканирует учитываемые отзывы от новых к старым.
    full=True — пройти весь период повторно, иначе остановиться на известной странице."""
    from playwright.sync_api import sync_playwright

    known = {
        str(row[0]) for row in con.execute("SELECT id FROM reviews WHERE detail_loaded=1")
    }
    last_id = None
    page_no = 0
    checked = 0
    chats_this_run = 0
    skipped_this_run = 0
    failed = False

    print(f"Проверка отзывов с {cutoff.isoformat()} по {end_date.isoformat()} (только учитываемые отзывы)")

    with sync_playwright() as p:
        browser = p.chromium.launch(headless=not headed)
        context = browser.new_context(
            locale="ru-RU",
            user_agent=("Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                        "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/124.0 Safari/537.36"),
        )
        list_page = context.new_page()
        detail_page = context.new_page()

        while True:
            page_no += 1
            url = BASE + "?is_countable=on" + (f"&lastId={last_id}" if last_id else "")
            html = fetch_list_page(list_page, url)
            if html is None:
                failed = True
                break

            cards = parse_listing_cards(list_page)
            if not cards:
                print(f"Стр. {page_no}: карточки отзывов не найдены.")
                save_debug(list_page, page_no)
                failed = True
                break

            oldest = min(card["review_date"] for card in cards)
            newest = max(card["review_date"] for card in cards)
            if newest < cutoff:
                print(f"Стр. {page_no}: отзывы старше выбранного периода ({oldest} … {newest}).")
                break

            page_checked = 0
            page_chats = 0
            page_skipped = 0
            pending = [c for c in cards if cutoff <= c["review_date"] <= end_date and (full or c["id"] not in known)]

            for item in pending:
                review_text, title, detail_loaded = fetch_review_text(detail_page, item)
                decision, trigger = classify_chat(review_text, title)
                is_chat = decision == "include"
                # Если полная страница не открылась, классифицируем превью,
                # но оставляем detail_loaded=0, чтобы следующая проверка повторила попытку.
                stamp = now_msk().isoformat(timespec="seconds")
                con.execute(
                    """INSERT OR REPLACE INTO reviews
                       (id, review_date, rating, title, review_text, is_chat,
                        trigger_text, detail_loaded, updated_at, decision)
                       VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)""",
                    (int(item["id"]), item["review_date"].isoformat(), item["rating"],
                     (title or item["title"]) if keep_text else "",
                     review_text if keep_text else "", int(is_chat), trigger,
                     int(detail_loaded), stamp, decision),
                )
                con.commit()
                page_checked += 1
                checked += 1
                if is_chat:
                    page_chats += 1
                    chats_this_run += 1
                else:
                    page_skipped += 1
                    skipped_this_run += 1
                if not detail_loaded:
                    print(
                        f"  Внимание: полный текст отзыва {item['id']} не получен; "
                        "пока использовано превью. При следующем запуске парсер попробует ещё раз."
                    )
                if detail_loaded:
                    known.add(item["id"])
                time.sleep(random.uniform(0.25, 0.65))

            print(
                f"Стр. {page_no}: карточек {len(cards)}, проверено новых/повторных {page_checked}, "
                f"чатов {page_chats}, пропущено не-чатов {page_skipped}, "
                f"даты {oldest} … {newest}"
            )

            if oldest < cutoff and newest < cutoff:
                break
            if not full and not pending:
                print("Дошёл до уже проверенных отзывов — дальше не иду.")
                break

            new_last_id = cards[-1]["id"]
            if new_last_id == last_id:
                break
            last_id = new_last_id
            time.sleep(random.uniform(1.0, 1.8))

        detail_page.close()
        list_page.close()
        browser.close()

    print(f"За этот прогон проверено отзывов: {checked}; чатов найдено: {chats_this_run}; не чаты пропущены: {skipped_this_run}")
    return not failed


def fives_needed(n, score_sum, target=4.0):
    if n == 0 or score_sum / n >= target:
        return 0
    return math.ceil((target * n - score_sum) / (5 - target))


def month_stats(rows, target=4.0):
    by_month = defaultdict(lambda: [0, 0, 0, 0, 0])
    for review_date, rating in rows:
        by_month[f"{review_date.year}-{review_date.month:02d}"][rating - 1] += 1
    result = {}
    for month, counts in by_month.items():
        total = sum(counts)
        score_sum = sum((idx + 1) * count for idx, count in enumerate(counts))
        result[month] = {
            "counts": counts,
            "n": total,
            "avg": score_sum / total if total else 0,
            "need": fives_needed(total, score_sum, target),
        }
    return result



def months_between(start_date, end_date):
    """Все календарные месяцы периода, включая месяцы без отзывов."""
    current = month_start(start_date)
    last = month_start(end_date)
    result = []
    while current <= last:
        result.append(f"{current.year}-{current.month:02d}")
        if current.month == 12:
            current = date(current.year + 1, 1, 1)
        else:
            current = date(current.year, current.month + 1, 1)
    return result

def month_status(st, is_current):
    if st["n"] == 0:
        return "нет отзывов"
    if st["need"] == 0:
        return "✓ цель достигнута"
    return f"{'не хватает' if is_current else 'не хватило'} {st['need']}"


def write_site_status(out_dir, stats, months, target, current_month,
                      checked_total, uncertain_count):
    """status.json для страницы сайта. months — от новых к старым."""
    import json
    items = []
    for month in months:
        st = stats.get(month) or {"counts": [0, 0, 0, 0, 0], "n": 0, "avg": 0, "need": 0}
        items.append({
            "month": month,
            "counts": st["counts"],
            "n": st["n"],
            "avg": round(st["avg"], 2) if st["n"] else None,
            "need": st["need"],
            "status": month_status(st, month == current_month),
            "current": month == current_month,
        })
    data = {
        "updated": now_msk().strftime("%d.%m.%Y %H:%M") + " МСК",
        "target": target,
        "checked_total": checked_total,
        "uncertain": uncertain_count,
        "months": items,
    }
    Path(out_dir, "status.json").write_text(
        json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")


def read_target(path, default=4.0):
    try:
        from openpyxl import load_workbook
        value = load_workbook(path, data_only=True)["Таблица"]["B1"].value
        value = float(value)
        return value if 0 < value < 5 else default
    except Exception:
        return default


def write_xlsx(rows_full, uncertain_rows, months, target, current_month, path):
    """Сохраняет Excel в стиле старого парсера. На листе «Отзывы» только чаты."""
    from openpyxl import Workbook
    from openpyxl.formatting.rule import FormulaRule
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    font = "Arial"
    plain = Font(name=font, size=10)
    bold = Font(name=font, size=10, bold=True)
    white_bold = Font(name=font, size=10, bold=True, color="FFFFFF")
    blue = Font(name=font, size=10, bold=True, color="0000FF")
    head_fill = PatternFill("solid", start_color="305496", end_color="305496")
    input_fill = PatternFill("solid", start_color="FFFF00", end_color="FFFF00")
    center = Alignment(horizontal="center", vertical="center")

    wb = Workbook()
    ws = wb.active
    ws.title = "Таблица"
    rv = wb.create_sheet("Отзывы")
    rq = wb.create_sheet("Сомнительные")

    headers = [
        "ID отзыва", "Дата", "Оценка", "Месяц",
        "Почему распознан как чат", "Ссылка на отзыв", "Текст отзыва",
    ]
    for col, header in enumerate(headers, 1):
        cell = rv.cell(row=1, column=col, value=header)
        cell.font, cell.fill, cell.alignment = white_bold, head_fill, center

    for row_idx, (rid, review_date, rating, trigger, review_text, title) in enumerate(rows_full, start=2):
        rv.cell(row=row_idx, column=1, value=str(rid)).font = plain
        date_cell = rv.cell(row=row_idx, column=2, value=review_date)
        date_cell.number_format = "DD.MM.YYYY"
        date_cell.font = plain
        rv.cell(row=row_idx, column=3, value=rating).font = plain
        rv.cell(row=row_idx, column=4, value=f"{review_date.year}-{review_date.month:02d}").font = plain

        reason_cell = rv.cell(row=row_idx, column=5, value=trigger)
        reason_cell.font = plain
        reason_cell.alignment = Alignment(vertical="top", wrap_text=True)

        # На Банки.ру карточки ведут на /services/responses/bank/response/<ID>/.
        review_link = f"https://www.banki.ru/services/responses/bank/response/{rid}/"
        link_cell = rv.cell(row=row_idx, column=6, value="Открыть отзыв")
        link_cell.hyperlink = review_link
        link_cell.style = "Hyperlink"
        link_cell.font = blue

        text_cell = rv.cell(row=row_idx, column=7, value=review_text)
        text_cell.font = plain
        text_cell.alignment = Alignment(vertical="top", wrap_text=True)
        rv.row_dimensions[row_idx].height = 70

    # Отдельный лист только для случаев, где классификатор не уверен.
    q_headers = ["ID отзыва", "Дата", "Оценка", "Почему сомнительно", "Ссылка на отзыв", "Текст отзыва"]
    for col, header in enumerate(q_headers, 1):
        cell = rq.cell(row=1, column=col, value=header)
        cell.font, cell.fill, cell.alignment = white_bold, head_fill, center
    for row_idx, (rid, review_date, rating, trigger, review_text, title) in enumerate(uncertain_rows, start=2):
        rq.cell(row=row_idx, column=1, value=str(rid)).font = plain
        c = rq.cell(row=row_idx, column=2, value=review_date)
        c.number_format = "DD.MM.YYYY"
        c.font = plain
        rq.cell(row=row_idx, column=3, value=rating).font = plain
        c = rq.cell(row=row_idx, column=4, value=trigger)
        c.font = plain
        c.alignment = Alignment(vertical="top", wrap_text=True)
        c = rq.cell(row=row_idx, column=5, value="Открыть отзыв")
        c.hyperlink = f"https://www.banki.ru/services/responses/bank/response/{rid}/"
        c.style = "Hyperlink"
        c.font = blue
        c = rq.cell(row=row_idx, column=6, value=review_text)
        c.font = plain
        c.alignment = Alignment(vertical="top", wrap_text=True)
        rq.row_dimensions[row_idx].height = 80
    for col, width in {"A": 15, "B": 13, "C": 9, "D": 58, "E": 19, "F": 90}.items():
        rq.column_dimensions[col].width = width
    rq.freeze_panes = "A2"
    rq.auto_filter.ref = f"A1:F{max(len(uncertain_rows) + 1, 2)}"

    last_rv = max(len(rows_full) + 1, 2)
    for col, width in {
        "A": 15, "B": 13, "C": 9, "D": 10,
        "E": 48, "F": 19, "G": 80,
    }.items():
        rv.column_dimensions[col].width = width
    rv.freeze_panes = "A2"
    rv.auto_filter.ref = f"A1:G{last_rv}"

    # Лист сводки повторяет структуру старого Excel-файла.
    ws["A1"], ws["B1"] = "Целевая средняя", float(target)
    ws["A2"], ws["B2"] = "Текущий месяц", current_month
    ws["A1"].font = ws["A2"].font = bold
    ws["B1"].font, ws["B1"].fill = blue, input_fill
    ws["B1"].number_format = "0.0"
    ws["B1"].alignment = ws["B2"].alignment = center

    headers = ["Месяц", 1, 2, 3, 4, 5, "Всего", "Средняя", "Пятёрок до цели", "Статус"]
    for col, header in enumerate(headers, 1):
        cell = ws.cell(row=3, column=col, value=header)
        cell.font, cell.fill, cell.alignment = white_bold, head_fill, center

    actual_months = months or [current_month]
    first = 4
    for idx, month in enumerate(actual_months):
        row = first + idx
        ws.cell(row=row, column=1, value=month).font = bold
        for col in range(2, 7):
            letter = get_column_letter(col)
            formula = (
                f"=COUNTIFS(Отзывы!$D$2:$D${last_rv},$A{row},"
                f"Отзывы!$C$2:$C${last_rv},{letter}$3)"
            )
            cell = ws.cell(row=row, column=col, value=formula)
            cell.font, cell.alignment = plain, center
        ws.cell(row=row, column=7, value=f"=SUM(B{row}:F{row})")
        ws.cell(row=row, column=8, value=(
            f"=IF(G{row}=0,0,SUMPRODUCT($B$3:$F$3,B{row}:F{row})/G{row})"
        ))
        ws.cell(row=row, column=9, value=(
            f'=IF(G{row}=0,"—",IF(H{row}>=$B$1,0,'
            f'ROUNDUP(ROUND(($B$1*G{row}-SUMPRODUCT($B$3:$F$3,B{row}:F{row}))'
            f'/(5-$B$1),9),0)))'
        ))
        ws.cell(row=row, column=10, value=(
            f'=IF(G{row}=0,"нет отзывов",IF(I{row}=0,"✓ цель достигнута",'
            f'IF($A{row}=$B$2,"не хватает ","не хватило ")&I{row}))'
        ))
        for col in (7, 8, 9, 10):
            ws.cell(row=row, column=col).font = plain
            ws.cell(row=row, column=col).alignment = center
        ws.cell(row=row, column=8).number_format = "0.00"

    last = first + max(len(actual_months), 1) - 1
    data_range = f"A{first}:J{last}"
    ws.conditional_formatting.add(data_range, FormulaRule(
        formula=[f"AND($G{first}>0,$H{first}>=$B$1)"],
        fill=PatternFill("solid", start_color="C6EFCE", end_color="C6EFCE"),
    ))
    ws.conditional_formatting.add(data_range, FormulaRule(
        formula=[f"AND($G{first}>0,$H{first}<$B$1)"],
        fill=PatternFill("solid", start_color="FFC7CE", end_color="FFC7CE"),
    ))

    note_row = last + 2
    ws.cell(row=note_row, column=1, value=(
        "В таблицу попадают отзывы, в которых клиент оценивает именно чат-обслуживание "
        "или обращается за самостоятельной консультацией. Не считаются обращения через официальную форму, а также упоминания чата внутри претензий к операциям, комиссиям, продуктам или партнёрским сервисам. Проблемы с продуктами, "
        "операциями и офисным обслуживанием не засчитываются только из-за упоминания чата. "
        "Лист «Отзывы» содержит тексты, причины классификации и ссылки для проверки. "
        "Жёлтая ячейка B1 — целевая средняя, её можно менять."
    )).font = Font(name=font, size=9, italic=True, color="595959")
    ws.merge_cells(start_row=note_row, start_column=1, end_row=note_row, end_column=10)

    for col, width in zip("ABCDEFGHIJ", (17, 7, 7, 7, 7, 7, 9, 10, 17, 24)):
        ws.column_dimensions[col].width = width
    ws.freeze_panes = "B4"
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Сбор отзывов именно об обслуживании в чатах ПСБ с декабря 2026 года")
    parser.add_argument("--start", default="2026-12", help="стартовый месяц ГГГГ-ММ (по умолчанию 2026-12)")
    parser.add_argument("--end", default=None, help="последняя дата ГГГГ-ММ-ДД (по умолчанию сегодня)")
    parser.add_argument("--target", type=float, default=None, help="целевая средняя оценка (по умолчанию 4.0)")
    parser.add_argument("--out", default="Оценки по чатам с декабря", help="папка для Excel-файла")
    parser.add_argument("--db", default=DEFAULT_DB, help="путь к отдельной базе SQLite")
    parser.add_argument("--rescan", action="store_true", help="повторно проверить все отзывы с --start")
    parser.add_argument("--headed", action="store_true", help="показывать окно Chromium")
    parser.add_argument("--site", action="store_true",
                        help="режим сайта/GitHub: пишет status.json в --out, тексты отзывов не сохраняет")
    parser.add_argument("--keep-text", action="store_true",
                        help="сохранять тексты отзывов и в режиме --site")
    args = parser.parse_args()

    if args.target is not None and not (0 < args.target < 5):
        parser.error("--target должен быть больше 0 и меньше 5")

    start = parse_start(args.start)
    end_date = parse_end_date(args.end)
    if end_date < start:
        parser.error("--end не может быть раньше стартового месяца")
    out_dir = Path(args.out).expanduser()
    out_dir.mkdir(parents=True, exist_ok=True)
    xlsx_path = out_dir / XLSX_NAME
    keep_text = (not args.site) or args.keep_text
    target = args.target if args.target is not None else read_target(xlsx_path)

    con = db_connect(args.db)
    try:
        existing_max = con.execute("SELECT MAX(review_date) FROM reviews").fetchone()[0]
        if args.rescan or not existing_max:
            cutoff = start
            full = True
        else:
            last_date = date.fromisoformat(existing_max)
            cutoff = max(start, month_start(last_date))
            full = False

        ok = scrape(
            con,
            cutoff=cutoff,
            end_date=end_date,
            full=full or args.rescan,
            headed=args.headed,
            keep_text=keep_text,
        )
        if not ok:
            print("Сбор не завершён: Excel не перезаписываю. Проверь debug_chat_page_*.txt/html.")
            sys.exit(1)

        def load_rows(decision):
            return [
                (int(rid), date.fromisoformat(review_date), int(rating), trigger or "",
                 review_text or "", title or "")
                for rid, review_date, rating, trigger, review_text, title in con.execute(
                    """SELECT id, review_date, rating, trigger_text, review_text, title
                       FROM reviews WHERE decision=? AND review_date>=? AND review_date<=?
                       ORDER BY review_date DESC, id DESC""",
                    (decision, start.isoformat(), end_date.isoformat()),
                )
            ]
        rows = load_rows("include")
        uncertain_rows = load_rows("review")
        checked_total = con.execute(
            "SELECT COUNT(*) FROM reviews WHERE review_date>=? AND review_date<=?",
            (start.isoformat(), end_date.isoformat()),
        ).fetchone()[0]
    finally:
        con.close()

    current_month = end_date.strftime("%Y-%m")
    stats = month_stats([(row[1], row[2]) for row in rows], target)
    months = list(reversed(months_between(start, end_date)))

    if not keep_text:
        # Тексты не храним: в Excel вместо них пояснение, а проверить можно по ссылке.
        rows = [(rid, d, r, trig, NO_TEXT_NOTE, "") for rid, d, r, trig, _t, _h in rows]
        uncertain_rows = [(rid, d, r, trig, NO_TEXT_NOTE, "") for rid, d, r, trig, _t, _h in uncertain_rows]

    write_xlsx(rows, uncertain_rows, months, target, current_month, xlsx_path)
    if args.site:
        write_site_status(out_dir, stats, months, target, current_month,
                          checked_total, len(uncertain_rows))

    print("\nИТОГ ПО ЧАТАМ")
    if not stats:
        print(f"{current_month}: пока нет распознанных отзывов о чатах.")
    else:
        print(f"{'Месяц':<9}{'1':>5}{'2':>5}{'3':>5}{'4':>5}{'5':>6}{'Всего':>7}{'Средняя':>9}")
        for month in sorted(stats, reverse=True):
            st = stats[month]
            c = st["counts"]
            print(f"{month:<9}{c[0]:>5}{c[1]:>5}{c[2]:>5}{c[3]:>5}{c[4]:>6}{st['n']:>7}{st['avg']:>9.2f}")
    print(f"\nВ Excel включено отзывов о чатах: {len(rows)}")
    print(f"Отзывов для ручной проверки: {len(uncertain_rows)} (лист «Сомнительные»)")
    print(f"Excel: {xlsx_path.resolve()}")
    print(f"База: {Path(args.db).expanduser().resolve()}")


if __name__ == "__main__":
    main()
