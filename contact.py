import copy
import re
from pathlib import Path

import pendulum

from Utils.utils import find_numbers_and_ranges, get_dates_certs
from config import (
    OUT_DOCX_PATH,
    OUT_PDF_PATH,
    DIR_PDF_FOR_MERGE,
    print_docx,
)
from course import Course


class Contact:
    def __init__(
            self,
            data: tuple,
            courses_list: list[Course],
            templates_list: list[str],
    ):
        self.status = False
        self.data = data

        # Инициализация
        self._init_basic_data()
        self._validate_data()

        self._init_dates()
        self._init_course(courses_list)
        self._init_templates(templates_list)
        self._init_paths()

    # --------------------------------------------------
    # Основные данные
    # --------------------------------------------------

    def _init_basic_data(self):
        """Инициализация основных данных контакта."""

        self.certificate_number = self.data[0]

        self.date_start_raw = self.data[2]
        self.date_stop_raw = self.data[3]

        self.abr_course = self.data[4]
        self.templates_raw = self.data[6]

        self.name_rus = self.data[7]
        self.name_eng = self.data[8]
        self.email = self.data[9]
        self.gender = self.data[10]

        if isinstance(self.email, str):
            self.email = self.email.lower()

    def _validate_data(self):
        """Проверка обязательных полей."""

        empty_fields = []

        if not self.certificate_number:
            empty_fields.append('Номер сертификата')

        if not self.date_start_raw:
            empty_fields.append('Дата начала')

        if not self.date_stop_raw:
            empty_fields.append('Дата окончания')

        if not self.abr_course:
            empty_fields.append('Аббревиатура курса')

        if not self.gender:
            empty_fields.append('Пол')

        if empty_fields:
            raise ValueError(
                f'{self.certificate_number}: '
                f'Не заполнены обязательные поля: '
                f'{", ".join(empty_fields)}'
            )

    # --------------------------------------------------
    # Даты
    # --------------------------------------------------

    @staticmethod
    def _parse_date(value) -> pendulum.DateTime:
        """Преобразование даты в Pendulum DateTime."""

        if isinstance(value, str):
            return pendulum.from_format(value, 'D.M.YYYY')

        return pendulum.instance(value)

    def _init_dates(self):
        """Инициализация и проверка дат."""

        self.date_start = self._parse_date(self.date_start_raw)
        self.date_stop = self._parse_date(self.date_stop_raw)

        if self.date_start > self.date_stop:
            raise ValueError(
                f'{self.certificate_number}: '
                'Дата начала курса больше даты окончания'
            )

        self.issue_date_rus = get_dates_certs(self.date_stop)

        self.course_date_rus = get_dates_certs(
            self.date_start,
            self.date_stop,
        )

        self.course_date_eng = get_dates_certs(
            self.date_start,
            self.date_stop,
        )

        if self.course_date_rus is None:
            raise ValueError(
                f'{self.certificate_number}: course_date_rus'
            )

        self.small_date = (
            f'{self.date_start.format("DD.MM.YYYY")}-'
            f'{self.date_stop.format("DD.MM.YYYY")}'
        )

        self.dir_name = f'{self.abr_course}_{self.small_date}'

    # --------------------------------------------------
    # Курс
    # --------------------------------------------------

    def _init_course(self, courses_list: list[Course]):
        """Инициализация курса."""

        self.course = self._get_course(courses_list)

        self._validate_course()

        self.course_name_rus = self.course.name_rus
        self.course_name_eng = self.course.name_eng
        self.hours_rus = self.course.hour_rus
        self.hours_eng = self.course.hour_eng

    def _get_course(self, courses_list: list[Course]) -> Course:
        """Поиск и копирование курса."""

        course = next(
            (
                course
                for course in courses_list
                if course.abr == self.abr_course
            ),
            None,
        )

        if course is None:
            raise ValueError(
                f'{self.certificate_number}: '
                f'course not found ({self.abr_course})'
            )

        return copy.copy(course)

    def _validate_course(self):
        """Проверка курса."""

        if not self.course.templates:
            raise ValueError(
                f'{self.certificate_number}: templates is null'
            )

    # --------------------------------------------------
    # Шаблоны
    # --------------------------------------------------

    def _init_templates(self, templates_list: list[str]):
        """Выбор шаблонов документов."""

        template_num = find_numbers_and_ranges(self.templates_raw)

        if template_num:
            self.docx_list_files_name_templates = [
                templates_list[i]
                for i in template_num
            ]
        else:
            self.docx_list_files_name_templates = (
                self.course.templates.copy()
            )

    # --------------------------------------------------
    # Пути к файлам
    # --------------------------------------------------

    def _init_paths(self):
        """Инициализация путей к документам."""

        self.set_templates(
            self.docx_list_files_name_templates
        )

    @staticmethod
    def _clean_str(value):
        """Очистка строки от лишних пробелов."""

        if isinstance(value, str):
            return re.sub(r'\s+', ' ', value).strip()

        return value

    def set_templates(self, templates_files: list[str]):
        """Формирование путей для выбранных шаблонов."""

        self.docx_list_files_name_templates = templates_files.copy()

        self.files_out_pdf = {}
        self.files_out_docx = {}

        for file_name in self.docx_list_files_name_templates:
            docx_path, pdf_path = self.get_path_doc_pdf(file_name)

            self.files_out_docx[file_name] = docx_path
            self.files_out_pdf[file_name] = pdf_path

    def get_path_doc_pdf(self, file_name: str) -> tuple[str, str]:
        """Получение путей DOCX и PDF."""

        name = self._clean_str(self.name_rus)
        name = re.sub(r'\s+', '_', name or '')

        # Основная директория
        path = (
                Path(OUT_DOCX_PATH)
                / self.date_start.format('YYYY')
                / self.date_start.format('MM')
                / self.dir_name
        )

        # Печатные документы
        prefix = 'p_' if file_name in print_docx else ''

        if prefix:
            path /= DIR_PDF_FOR_MERGE

        # Имя файла
        filename = (
            f'{prefix}{file_name[0]}_{self.dir_name}_'
            f'{self.certificate_number}_{name}'
        )

        if self.email:
            filename += f'_{self.email}'

        # DOCX
        docx_path = path / f'{filename}.docx'

        # PDF
        relative_path = docx_path.relative_to(Path(OUT_DOCX_PATH))

        pdf_path = (
                Path(OUT_PDF_PATH) / relative_path
        ).with_suffix('.pdf')

        return str(docx_path), str(pdf_path)

    # --------------------------------------------------
    # Сравнение объектов
    # --------------------------------------------------

    @property
    def _comparison_data(self) -> tuple:
        """Данные, определяющие равенство контактов."""

        return (
            self.certificate_number,
            self.abr_course,
            self.name_rus,
            self.name_eng,
            self.email,
            self.gender,
            self.date_start,
            self.date_stop,
            tuple(self.docx_list_files_name_templates),
            self.course.name_rus,
            tuple(self.course.templates),
        )

    def __eq__(self, other):
        if not isinstance(other, Contact):
            return NotImplemented

        return self._comparison_data == other._comparison_data

    def __hash__(self):
        return hash(self._comparison_data)

    # --------------------------------------------------
    # Строковое представление
    # --------------------------------------------------

    def __str__(self):
        return (
            f'{self.certificate_number}_'
            f'{self.abr_course}_'
            f'{self.small_date}_'
            f'{self.name_rus}'
        )
