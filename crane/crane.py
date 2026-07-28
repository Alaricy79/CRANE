import os
from ptah.core import (PtahData as PD,
                       PtahProcessor as PP,
                       PtahError as PE,
                       RevenantData as RD,
                       RevenantProcessor as RP,
                       Validators)
from pprint import pprint
import pandas as pd
from pathlib import Path


BASE_DIR = Path(__file__).resolve().parent


def std_dic(path: str | Path) -> dict[str, str]:
    """
    Считывает Excel-файлы из папки со стандартами.

    Если в файле есть колонка 'std' и первая ячейка заполнена, использует её
    как имя стандарта. Иначе использует имя файла без расширения.

    Возвращает словарь:
        {
            "название стандарта": "путь/к/файлу.xlsx"
        }
    """
    folder = Path(path)

    if not folder.is_absolute():
        folder = BASE_DIR / folder

    if not folder.exists() or not folder.is_dir():
        print(f'Папка со стандартами не найдена: "{folder}"')
        return {}

    standards: dict[str, str] = {}

    for file_path in folder.iterdir():
        if file_path.suffix.lower() not in {".xls", ".xlsx", ".xlsm"}:
            continue

        try:
            df = pd.read_excel(file_path)
        except (OSError, ValueError, ImportError):
            continue

        std_name = file_path.stem

        if "std" in df.columns and not df.empty:
            raw_std_name = df.loc[0, "std"]

            if pd.notna(raw_std_name) and str(raw_std_name).strip():
                std_name = str(raw_std_name).strip()

        standards[std_name] = str(file_path)

    if not standards:
        print(f'В папке "{folder}" не найдено подходящих Excel-файлов')

    return standards


def is_in_table(value, filename, name='name'):
    value = RD(
       name=name,
       value=value,
       filter='=='
    )
    obj = RP([value], os.path.join(BASE_DIR, filename))
    obj.process()
    df = obj.result_df
    if len(df) == 1:
        return True
    return False


class CraneProcessor(Validators):
    @staticmethod
    def std_validator(std_dict):
        if set(std_dict.keys()) == {'name', 'path'}:
            path = os.path.join(BASE_DIR, std_dict['path'])
            name = std_dict['name']
            if name in std_dic(path).keys():
                return True
            else:
                return False
        else:
            raise PE(f'Неверный формат словаря {set(std_dict.keys())}, '
                     f'должен быть {{name, path}}')

    @staticmethod
    def aux_mod_def(aux_cap, mod):
        if aux_cap is None:
            return None
        else:
            return mod

    @staticmethod
    def hoist_speed_defaulter(cap, mod):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                    value=mod,
                    filter='=='
                    )
        speed_df = RP([cap_rd, mod_rd],
                      os.path.join(
                          BASE_DIR, 'crane_utils/cap_mod_speed_defaults.xlsx'
                          )
                      )
        speed_df.process()
        return float(speed_df.result_df['speed'].values[0])

    @staticmethod
    def trolley_speed_defaulter(cap, mod, span):
        if cap is None or mod is None or span is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                    value=mod,
                    filter='cl'
                    )
        span_rd = RD(name='span',
                     value=span,
                     filter='cl'
                     )
        speed_df = RP([cap_rd, mod_rd, span_rd],
                      os.path.join(
            BASE_DIR, 'crane_utils/cap_mod_span_trolley_speed_defaults.xlsx'
                          )
                      )
        speed_df.process()
        return float(speed_df.result_df['speed'].values[0])

    @staticmethod
    def bridge_speed_defaulter(cap, mod):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                    value=mod,
                    filter='cl'
                    )
        speed_df = RP([cap_rd, mod_rd],
                      os.path.join(
                    BASE_DIR, 'crane_utils/cap_mod_bridge_speed_defaults.xlsx'
                          )
                      )
        speed_df.process()
        return float(speed_df.result_df['speed'].values[0])

    @staticmethod
    def drum_diam_defaulter(cap, height):
        if cap is None or height is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        height_rd = RD(name='height',
                       value=height,
                       filter='cl'
                       )
        diam_df = RP([cap_rd, height_rd],
                     os.path.join(
                    BASE_DIR, 'crane_utils/cap_height_tube_defaults.xlsx'
                          )
                     )
        diam_df.process()
        return float(diam_df.result_df['diam'].values[0])

    @staticmethod
    def hoist_red_cap_mod_defaulter(cap, mod):
        if cap is None and mod is None:
            return None
        if (mod <= 5 and cap <= 32) or (mod <= 7 and cap <= 20):
            return {
                'path': 'reductors_/',
                'name': 'JRTFA'
                }
        return {
                'path': 'reductors_/',
                'name': 'Boneng_H'
                }

    @staticmethod
    def hook_cap_defaulter(cap):
        if cap is None:
            return None
        if cap <= 50:
            return {
                'path': 'hooks_/',
                'name': 'кат.1 ГОСТ 34680-2020'
                }
        return {
                'path': 'hooks_/',
                'name': 'DIN 15 401 P'
                }

    @staticmethod
    def brake_defaulter(red_std, mot_std):
        if red_std is None or mot_std is None:
            return None
        if red_std['name'] == 'JRTFA' or mot_std['name'] == 'JEI 4 JDN':
            return {
                'path': 'brakes_/',
                'name': 'Встроенные'
                }
        return {
                'path': 'brakes_/',
                'name': 'TKG'
                }

    @staticmethod
    def crane_rail_defaulter(cap, mod):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                       value=mod,
                       filter='cl'
                       )
        rail_df = RP([cap_rd, mod_rd],
                     os.path.join(
                    BASE_DIR, 'crane_utils/cap_mod_crane_rail_defaults.xlsx'
                          )
                     )
        rail_df.process()
        return str(rail_df.result_df['rail'].values[0])

    @staticmethod
    def trolley_rail_defaulter(cap, mod):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                       value=mod,
                       filter='cl'
                       )
        rail_df = RP([cap_rd, mod_rd],
                     os.path.join(
                    BASE_DIR, 'crane_utils/cap_mod_crane_rail_defaults.xlsx'
                          )
                     )
        rail_df.process()
        return str(rail_df.result_df['troll_rail'].values[0])

    @staticmethod
    def n_ropes_defaulter(cap, mod):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                    value=mod,
                    filter='cl'
                    )
        n_ropes_df = RP([cap_rd, mod_rd],
                        os.path.join(
                        BASE_DIR, 'crane_utils/cap_mod_n_ropes_defaults.xlsx'
                        )
                        )
        n_ropes_df.process()
        return int(n_ropes_df.result_df['n_ropes'].values[0])

    @staticmethod
    def crane_wheel_qnt_defaulter(cap, mod, span):
        if cap is None or mod is None:
            return None
        cap_rd = RD(name='cap',
                    value=cap,
                    filter='cl',
                    )
        mod_rd = RD(name='mod',
                    value=mod,
                    filter='cl'
                    )
        span_rd = RD(name='span',
                     value=span,
                     filter='cl')
        n_wheel_df = RP([cap_rd, mod_rd, span_rd],
                        os.path.join(
                    BASE_DIR, 'crane_utils/cap_mod_span_bridge_qnt_wheel.xlsx'
                        )
                        )
        n_wheel_df.process()
        return int(n_wheel_df.result_df['qnt'].values[0])

    @staticmethod
    def qnt_bridge_drive_defaulter(qnt_wheel):
        return int(qnt_wheel/2)

    @staticmethod
    def n_drum_cap_defaulter(cap):
        if cap <= 5:
            return 1
        else:
            return 2

    @staticmethod
    def hoist_n_rope_validator(n_ropes, qnt_drums, qnt_red,
                               qnt_mot, qnt_brake, n_drum):
        if any(x is None for x in [n_ropes, qnt_drums, qnt_red,
                                   qnt_mot, qnt_brake, n_drum]):
            return None
        if qnt_red != qnt_drums and ((qnt_drums / qnt_red != 2.0) and (qnt_red / qnt_drums != 2.0)):
            raise PE(f'Число редукторов ({qnt_red}) не согласовано с барабанами ({qnt_drums})!')
        elif qnt_mot not in range(qnt_red-1,
                                  max(qnt_red + 2, int(qnt_red * 2))):
            raise PE(f'Число моторов: {qnt_mot} не согласовано с числом редукторов:{qnt_red}!')
        elif qnt_brake < qnt_mot:
            raise PE(f'Тормозов: {qnt_brake} меньше моторов:{qnt_mot}!')
        elif n_ropes % (n_drum * qnt_drums) != 0:
            raise PE(f'Канатная система: {n_ropes} / {n_drum * qnt_drums} невозможна!')
        else:
            return True


CP = CraneProcessor

MIN_CAP = 0.5
MAX_CAP = 500
MIN_MOD = 1
MAX_MOD = 8
MIN_SPAN = 4.5
MAX_SPAN = 70.0
MIN_HEIGHT = 4.0
MAX_HEIGHT = 120
MIN_SPEED = 0.01
MAX_SPEED = 150
MIN_TUBE = 159
MAX_TUBE = 1600
BRIDGE_WHEELS_QNT = [4, 8, 16]

cap = PD(
    name='cap',
    level=0,
    validators=(CP.min_max_validator, [MIN_CAP, MAX_CAP]),
    postprocessor=(round, [2]),
)
hoist_speed = PD(
    name='hoist_speed',
    level=1,
    defaulter=(CP.hoist_speed_defaulter, ['cap', 'mod']),
    validators=(CP.min_max_validator, [MIN_SPEED, MAX_SPEED]),
    postprocessor=(round, [1]),
)
aux_cap = PD(
    name='aux_cap',
    level=1,
    validators=(CP.min_max_validator, [MIN_CAP, 'cap']),
    defaulter=None,
    postprocessor=(round, [2]),
    empty=True
)
aux_hoist_speed = PD(
    name='aux_hoist_speed',
    level=3,
    defaulter=(CP.hoist_speed_defaulter, ['aux_cap', 'aux_mod']),
    validators=(CP.min_max_validator, [MIN_SPEED, MAX_SPEED]),
    postprocessor=(round, [1]),
    empty=True
)
aux_height = PD(
    name='aux_height',
    defaulter='height',
    level=1,
    validators=(CP.min_max_validator, [MIN_HEIGHT, MAX_HEIGHT]),
    postprocessor=(round, [1]),
    empty=True
)
aux_mod = PD(
    name='aux_mod',
    level=2,
    validators='mod',
    defaulter=(CP.aux_mod_def, ['aux_cap', 'mod']),
    empty=True
)
mod = PD(
    name='mod',
    level=0,
    validators=[
        (CP.min_max_validator, [MIN_MOD, MAX_MOD]),
        CP.is_int
        ],
)
span = PD(
    name='span',
    level=0,
    validators=(CP.min_max_validator, [MIN_SPAN, MAX_SPAN]),
    postprocessor=(round, [3])
)
height = PD(
    name='height',
    level=0,
    validators=(CP.min_max_validator, [MIN_HEIGHT, MAX_HEIGHT]),
    postprocessor=(round, [1])
)
std_hoist_red = PD(
    name='std_hoist_red',
    level=1,
    validators=CP.std_validator,
    defaulter=(CP.hoist_red_cap_mod_defaulter, ['cap', 'mod'])
    )
aux_std_hoist_red = PD(
    name='aux_std_hoist_red',
    level=3,
    validators=CP.std_validator,
    defaulter=(CP.hoist_red_cap_mod_defaulter, ['aux_cap', 'aux_mod']),
    empty=True
    )
trolley_speed = PD(
    name='trolley_speed',
    defaulter=(CP.trolley_speed_defaulter, ['cap', 'mod', 'span']),
    level=1,
    validators=(CP.min_max_validator, [MIN_SPEED, MAX_SPEED]),
    postprocessor=(round, [1]),
)
bridge_speed = PD(
    name='bridge_speed',
    defaulter=(CP.bridge_speed_defaulter, ['cap', 'mod']),
    level=1,
    validators=(CP.min_max_validator, [MIN_SPEED, MAX_SPEED]),
    postprocessor=(round, [1]),
)
drum_diam = PD(
    name='drum_diam',
    defaulter=(CP.drum_diam_defaulter, ['cap', 'height']),
    level=1,
    validators=(CP.min_max_validator, [MIN_TUBE, MAX_TUBE]),
    postprocessor=int)
aux_drum_diam = PD(
    name='aux_drum_diam',
    defaulter=(CP.drum_diam_defaulter, ['aux_cap', 'aux_height']),
    level=2,
    validators=(CP.min_max_validator, [MIN_TUBE, MAX_TUBE]),
    postprocessor=int,
    empty=True)
std_hook = PD(
    name='std_hook',
    level=1,
    validators=CP.std_validator,
    defaulter=(CP.hook_cap_defaulter, ['cap'])
    )
aux_std_hook = PD(
    name='aux_std_hook',
    level=2,
    validators=CP.std_validator,
    defaulter=(CP.hook_cap_defaulter, ['aux_cap']),
    empty=True
    )
std_hoist_mot = PD(
    name='std_hoist_mot',
    level=1,
    validators=CP.std_validator,
    defaulter={
        'path': 'motors_/',
        'name': 'JEI 4 JDN'
    })
aux_std_hoist_mot = PD(
    name='aux_std_hoist_mot',
    level=2,
    validators=CP.std_validator,
    defaulter='std_hoist_mot'
)
std_hoist_brake = PD(
    name='std_hoist_brake',
    level=2,
    validators=CP.std_validator,
    defaulter=(CP.brake_defaulter, ['std_hoist_red', 'std_hoist_mot'])
)
aux_std_hoist_brake = PD(
    name='aux_std_hoist_brake',
    level=4,
    validators=CP.std_validator,
    defaulter=(CP.brake_defaulter, ['aux_std_hoist_red', 'aux_std_hoist_mot']),
    empty=True
)
aux_trolley_speed = PD(
    name='aux_trolley_speed',
    empty=True,
    defaulter='trolley_speed',
    level=2,
    validators='trolley_speed'
)
trolley_mod = PD(
    name='trolley_mod',
    level=1,
    defaulter='mod',
    validators='mod'
)
bridge_mod = PD(
    name='bridge_mod',
    level=1,
    defaulter='mod',
    validators='mod'
)
temp_min = PD(
    name='temp_min',
    defaulter=-20,
    level=1,
    validators=[
        (CP.min_max_validator, [-60, 5]),
        CP.is_int
        ],)
temp_max = PD(
    name='temp_max',
    defaulter=40,
    level=1,
    validators=[
        (CP.min_max_validator, [30, 80]),
        CP.is_int
        ],
    )
climate = PD(
    name='climate',
    level=1,
    defaulter='У3',
    validators=[lambda x: isinstance(x, str),
                lambda x: int(str(x)[-1])]
)
crane_way_length = PD(
    name='crane_way_length',
    empty=True,
    level=1,
    validators=lambda x: int(float(x)),
    postprocessor=int
)
crane_way_rail = PD(
    name='crane_way_rail',
    level=1,
    defaulter=(CP.crane_rail_defaulter, ['cap', 'mod']),
    validators=(is_in_table, ['crane_utils/RailsAll.xlsx'])
)
is_aux_trolley = PD(
    name='is_aux_trolley',
    level=1,
    defaulter=False,
    validators=lambda x: isinstance(bool(x), bool)
)
aux_trolley_mod = PD(
    name='aux_trolley_mod',
    level=1,
    defaulter='mod',
    validators='mod',
    empty=True
)
gripperty = PD(
    name='gripperty',
    level=1,
    defaulter=False,
    validators=lambda x: isinstance(bool(x), bool)
)
aux_gripperty = PD(
    name='aux_gripperty',
    level=1,
    defaulter=False,
    validators=lambda x: isinstance(bool(x), bool),
    empty=True
)
std_rope = PD(
    name='std_rope',
    level=1,
    validators=CP.std_validator,
    defaulter={'name': 'ГОСТ 7669-80',
               'path': 'ropes_/'}
    )
n_ropes = PD(
    level=5,
    name='n_ropes',
    defaulter=(CP.n_ropes_defaulter, ['cap', 'mod']),
    validators=[(CP.min_max_validator, [1, 36]),
                (CP.hoist_n_rope_validator, ['qnt_drums',
                                             'qnt_red',
                                             'qnt_mot',
                                             'qnt_brake',
                                             'n_drum'])
                ]
)
qnt_bridge_wheel = PD(
    level=1,
    name='qnt_bridge_wheel',
    validators=lambda x: x in BRIDGE_WHEELS_QNT,
    defaulter=(CP.crane_wheel_qnt_defaulter, ['cap', 'mod', 'span'])
)
qnt_bridge_drive = PD(
    level=2,
    name='qnt_bridge_drive',
    validators=lambda x: x * 2 in BRIDGE_WHEELS_QNT,
    defaulter=(CP.qnt_bridge_drive_defaulter, ['qnt_bridge_wheel'])
)
n_drum = PD(
    name='n_drum',
    level=1,
    validators=CP.is_int,
    defaulter=(CP.n_drum_cap_defaulter, ['cap'])
)
aux_n_ropes = PD(
    level=6,
    name='aux_n_ropes',
    defaulter=(CP.n_ropes_defaulter, ['aux_cap', 'aux_mod']),
    validators=[(CP.min_max_validator, [1, 36]),
                (CP.hoist_n_rope_validator, ['aux_qnt_drums',
                                             'aux_qnt_red',
                                             'aux_qnt_mot',
                                             'aux_qnt_brake',
                                             'aux_n_drum'])
                ],
    empty=True,
)
aux_n_drum = PD(
    name='aux_n_drum',
    level=3,
    validators=CP.is_int,
    defaulter=(CP.n_drum_cap_defaulter, ['aux_cap']),
    empty=True
)
qnt_drums = PD(
    name='qnt_drums',
    level=1,
    defaulter=1,
    validators=CP.is_int
)
qnt_red = PD(
    name='qnt_red',
    level=2,
    defaulter='qnt_drums',
    validators=CP.is_int
)
qnt_mot = PD(
    name='qnt_mot',
    level=3,
    defaulter='qnt_red',
    validators=CP.is_int
)
qnt_brake = PD(
    name='qnt_brake',
    level=4,
    defaulter='qnt_mot',
    validators=CP.is_int
)
qnt_hooks = PD(
    name='qnt_hooks',
    level=1,
    defaulter=1,
    validators=CP.is_int
)
aux_qnt_drums = PD(
    name='aux_qnt_drums',
    level=2,
    defaulter=1,
    validators=CP.is_int,
    empty=True,
)
aux_qnt_red = PD(
    name='aux_qnt_red',
    level=3,
    defaulter='aux_qnt_drums',
    empty=True,
    validators=CP.is_int
)
aux_qnt_mot = PD(
    name='aux_qnt_mot',
    level=4,
    defaulter='aux_qnt_red',
    empty=True,
    validators=CP.is_int
)
aux_qnt_brake = PD(
    name='aux_qnt_brake',
    level=5,
    defaulter='aux_qnt_mot',
    empty=True,
    validators=CP.is_int
)
aux_qnt_hooks = PD(
    name='aux_qnt_hooks',
    level=1,
    defaulter=1,
    empty=True,
    validators=CP.is_int
)
trolley_rail = PD(
    name='trolley_rail',
    level=1,
    defaulter=(CP.trolley_rail_defaulter, ['cap', 'mod']),
    validators=(is_in_table, ['crane_utils/RailsAll.xlsx'])
)
aux_std_rope = PD(
    name='aux_std_rope',
    level=2,
    validators='std_rope',
    defaulter='std_rope',
    empty=True
    )
qnt_trolley_wheel = PD(
    name='qnt_trolley_wheel',
    level=1,
    defaulter=4,
    validators=[lambda x: x in [4, 8], CP.is_int]
)
aux_qnt_trolley_wheel = PD(
    name='aux_qnt_trolley_wheel',
    level=2,
    defaulter='qnt_trolley_wheel',
    validators='qnt_trolley_wheel',
    empty=True
)
qnt_trolley_drive = PD(
    level=2,
    name='qnt_trolley_drive',
    validators=lambda x: x * 2 in [4, 8],
    defaulter=(CP.qnt_bridge_drive_defaulter, ['qnt_trolley_wheel'])
)
aux_qnt_trolley_drive = PD(
    level=3,
    name='aux_qnt_trolley_drive',
    validators=lambda x: x * 2 in [4, 8],
    defaulter=(CP.qnt_bridge_drive_defaulter, ['aux_qnt_trolley_wheel'])
)
std_bridge_red = PD(
    name='std_bridge_red',
    level=1,
    validators=CP.std_validator,
    defaulter={'name': 'JRTFA',
               'path': 'reductors_/'}
    )
std_bridge_mot = PD(
    name='std_bridge_mot',
    level=1,
    validators=CP.std_validator,
    defaulter={'name': 'JEI 4 JDN',
               'path': 'motors_/'}
    )


crane_ptah_template_dataset = {
    aux_qnt_trolley_drive,
    qnt_trolley_drive,
    aux_qnt_trolley_wheel,
    qnt_trolley_wheel,
    climate,
    temp_min,
    temp_max,
    crane_way_length,
    crane_way_rail,
    aux_trolley_mod,

    cap,
    aux_cap,
    aux_mod,
    mod,
    span,
    height,
    std_hoist_red,
    aux_std_hoist_red,
    hoist_speed,
    aux_hoist_speed,
    aux_height,
    trolley_speed,
    bridge_speed,
    drum_diam,
    aux_drum_diam,
    std_hook,
    std_rope,
    aux_std_rope,

    aux_std_hook,
    std_hoist_mot,
    std_bridge_red,
    std_bridge_mot,
    aux_std_hoist_mot,
    std_hoist_brake,
    aux_std_hoist_brake,
    aux_trolley_speed,
    trolley_mod,
    bridge_mod,
    is_aux_trolley,
    gripperty,
    aux_gripperty,
    n_ropes,
    n_drum,
    aux_n_ropes,
    aux_n_drum,
    qnt_bridge_wheel,
    qnt_bridge_drive,
    trolley_rail,

    qnt_drums,
    qnt_red,
    qnt_mot,
    qnt_brake,
    qnt_hooks,
    aux_qnt_drums,
    aux_qnt_red,
    aux_qnt_mot,
    aux_qnt_brake,
    aux_qnt_hooks

}

input_data = {
        'climate': 'УХЛ4',
        'temp_min': 0,
        'temp_max': 35,
        'crane_way_length': 96,
        'crane_way_rail': 'КР120',

        'cap': 75, 'aux_cap': 20,
        'mod': 5,
        'span': 22,
        'height': 18, 'aux_height': None,
        'hoist_speed': None, 'aux_hoist_speed': None,
        'trolley_speed': None,
        'bridge_speed': None,

        'aux_mod': None,
        'bridge_mod': None,
        'trolley_mod': None,

        'std_hook': None,
        'aux_std_hook': None,
        'std_hoist_red': None,
        'aux_std_hoist_red': None,
        'std_hoist_brake': None,
        'std_rope': None,
        'aux_std_rope': None,
        'std_hoist_mot': None,
        'aux_std_hoist_mot': None,
        'gripperty': None,
        'aux_qnt_trolley_drive': None,
        'qnt_drums': None,
        'qnt_trolley_drive': None,
        'qnt_red': None,
        'aux_qnt_trolley_wheel': None,
        'qnt_mot': None,
        'aux_gripperty': None,
        'aux_qnt_mot': None,
        'is_aux_trolley': None,
        'qnt_bridge_wheel': None,
        'std_bridge_red': None,
        'std_bridge_mot': None,
        'aux_qnt_red': None,
        'n_drum': None,
        'aux_trolley_speed': None,
        'qnt_trolley_wheel': None,
        'aux_qnt_brake': None,        
        'qnt_brake': None,
        'aux_qnt_hooks': None,
        'aux_n_drum': None,
        'aux_qnt_drums': None,
        'drum_diam': None,
        'aux_std_hoist_brake': None,
        'qnt_bridge_drive': None,
        'aux_n_ropes': None,
        'trolley_rail': None,
        'qnt_hooks': None,
        'aux_trolley_mod': None,
        'n_ropes': None,
        'aux_drum_diam': None
        }


crane_data = PP(crane_ptah_template_dataset)
crane_data.fit(input_data)
crane_data.process()
if crane_data.result_data['aux_cap'] is None:
    crane_data.key_remoover('aux')
#crane_data.remove_none()

pprint(crane_data.result_data)

# валидатор да/нет - чек списка и постпроцессор делающий буул
# нормлаьное размещение из ин тэйбл в ревенанте
# нужно hoist mod
print(len(input_data))
print(crane_data.max_level)
