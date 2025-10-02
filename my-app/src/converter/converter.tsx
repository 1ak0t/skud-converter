import React, {useState, CSSProperties, ChangeEventHandler} from 'react';
import "./converter.scss";

import {
    useCSVReader,
    lightenDarkenColor,
    formatFileSize,
} from 'react-papaparse';
import dayjs from "dayjs";
import 'dayjs/locale/ru';
import dayOfYear from 'dayjs/plugin/dayOfYear'
import {nanoid} from "nanoid";
import * as XLSX from 'xlsx';

dayjs.locale('ru');
dayjs.extend(dayOfYear);

const GREY = '#CCC';
const GREY_LIGHT = 'rgba(255, 255, 255, 0.4)';
const DEFAULT_REMOVE_HOVER_COLOR = '#A01919';
const REMOVE_HOVER_COLOR_LIGHT = lightenDarkenColor(
    DEFAULT_REMOVE_HOVER_COLOR,
    40
);
const GREY_DIM = '#686868';

const styles = {
    zone: {
        alignItems: 'center',
        border: `2px dashed ${GREY}`,
        borderRadius: 20,
        display: 'flex',
        flexDirection: 'column',
        height: '135px',
        justifyContent: 'center',
        padding: 15,
        width: '125px',
        margin: '30px auto',
        cursor: 'pointer',
    } as CSSProperties,
    file: {
        background: 'linear-gradient(to bottom, #EEE, #DDD)',
        borderRadius: 20,
        display: 'flex',
        height: 120,
        width: 120,
        position: 'relative',
        zIndex: 10,
        flexDirection: 'column',
        justifyContent: 'center',
    } as CSSProperties,
    info: {
        alignItems: 'center',
        display: 'flex',
        flexDirection: 'column',
        paddingLeft: 10,
        paddingRight: 10,
    } as CSSProperties,
    size: {
        backgroundColor: GREY_LIGHT,
        borderRadius: 3,
        marginBottom: '0.5em',
        justifyContent: 'center',
        display: 'flex',
    } as CSSProperties,
    name: {
        backgroundColor: GREY_LIGHT,
        borderRadius: 3,
        fontSize: 12,
        marginBottom: '0.5em',
    } as CSSProperties,
    progressBar: {
        bottom: 14,
        position: 'absolute',
        width: '100%',
        paddingLeft: 10,
        paddingRight: 10,
    } as CSSProperties,
    zoneHover: {
        borderColor: GREY_DIM,
    } as CSSProperties,
    default: {
        borderColor: GREY,
    } as CSSProperties,
    remove: {
        height: 23,
        position: 'absolute',
        right: 6,
        top: 6,
        width: 23,
    } as CSSProperties,
};

type ResultType = {
    data: string[][],
    errors: [],
    meta: [],
}

type RefactorResults = {
    name: string,
    date: string,
    order?: string,
    enter?: string,
    exit?: string,
}

function resultsNameSorted(a: RefactorResults, b: RefactorResults) {
    if (a.name > b.name) return 1;
    if (a.name == b.name) return 0;
    if (a.name < b.name) return -1;

    return 0;
}

function resultsDateSorted(a: RefactorResults, b: RefactorResults) {
    if (dayjs(a.date).isBefore(dayjs(b.date))) return -1;
    if (a.date == b.date) return 0;
    if (dayjs(a.date).isAfter(dayjs(b.date))) return 1;

    return 0;
}

const finalSort = (data: RefactorResults[]): RefactorResults[] => {
    const finalSorted: RefactorResults[] = [];
    const dateSorted: RefactorResults[] = [];
    dateSorted.push(...data.sort(resultsDateSorted));

    const dates: string[] = [];

    dateSorted.forEach((item) => {
        if(!dates.find(date => dayjs(date).dayOfYear() === dayjs(item.date).dayOfYear())) {
            dates.push(item.date);
        }
    });

    dates.forEach(date => {
        const nameSorted = dateSorted.filter(item => dayjs(item.date).dayOfYear() === dayjs(date).dayOfYear())
        finalSorted.push(...nameSorted.sort(resultsNameSorted));
    });
    return finalSorted;
}

function CSVReader() {
    const { CSVReader } = useCSVReader();
    const [zoneHover, setZoneHover] = useState(false);
    const [removeHoverColor, setRemoveHoverColor] = useState(
        DEFAULT_REMOVE_HOVER_COLOR
    );
    const [results, setResults] = useState<RefactorResults[]>([]);
    const [searchQuery, setSearchQuery] = useState('');
    const [inputDate, setInputDate] = useState<string>("");

    const tbl = React.useRef(null);

    const xport = React.useCallback(() => {
        const wb = XLSX.utils.table_to_book(tbl.current, {raw: true});
        XLSX.writeFile(wb, `Проходы СКУД.xlsx`);
    },[]);

    const handleInputChange = (event: React.ChangeEvent<HTMLInputElement>) => {
        setSearchQuery(event.target.value);
    };
    const handleInputDateChange = (event: React.ChangeEvent<HTMLInputElement>) => {
        setInputDate(event.target.value);
    };

    const filteredItems = results.filter(item => {
            if (item.name?.toLowerCase().includes(searchQuery.toLowerCase())) {
                return true;
            }
            return false;
        }
    ).filter(item => {
        if (inputDate !== "") {
            if (dayjs(item.date).format('DD.MM.YYYY') === dayjs(inputDate).format('DD.MM.YYYY')) {
                return true;
            }
            return false;
        }
        return true;
    });

    return (
        <CSVReader
            onUploadAccepted={(results: ResultType) => {
                const copyResults = {...results};
                const resultsShort: RefactorResults[] = [];
                copyResults.data.splice(0,1);
                copyResults.data.map((item) => {
                    resultsShort.push({
                        date: item[3],
                        name: item[1],
                        order: item[5]==="Scud_Ctrl_Main Door_Entrance Card Reader1" ? "Вход" : "Выход",
                    });
                })
                const resultsTable: RefactorResults[] = [];
                const names: string[] = [];
                resultsShort.map((item) => {
                    if (!names.find(name => name === item.name)) {
                        names.push(item.name);
                    }
                })
                names.map(name => {
                    const dates: string[] = [];
                    resultsShort.filter((item) => item.name === name).forEach((item) => {
                        if(!dates.find(date => dayjs(date).dayOfYear() === dayjs(item.date).dayOfYear())) {
                            dates.push(item.date);
                        }
                    });
                    dates.forEach(date => {
                        const onDate = resultsShort.filter((item) => item.name === name).filter((item) => dayjs(item.date).dayOfYear() === dayjs(date).dayOfYear());
                        const enters = onDate.filter(item => item.order === "Вход").sort(resultsDateSorted);
                        const exits = onDate.filter(item => item.order === "Выход").sort(resultsDateSorted);
                        resultsTable.push({
                            name: name,
                            date: date !== undefined ? date : "-",
                            enter: enters.length > 0 ? enters[0].date : "-",
                            exit: exits.length > 0 ? exits[exits.length-1].date : "-",
                        })
                    })
                })
                setResults(resultsTable);
                setZoneHover(false);
            }}
            onDragOver={(event: DragEvent) => {
                event.preventDefault();
                setZoneHover(true);
            }}
            onDragLeave={(event: DragEvent) => {
                event.preventDefault();
                setZoneHover(false);
            }}
            config={{
                encoding: "windows-1251"
            }}
        >
            {({
                  getRootProps,
                  acceptedFile,
                  ProgressBar,
                  getRemoveFileProps,
                  Remove,
              }: any) => (
                <>
                    <div
                        {...getRootProps()}
                        style={Object.assign(
                            {},
                            styles.zone,
                            zoneHover && styles.zoneHover
                        )}
                    >
                        {acceptedFile ? (
                            <>
                                <div style={styles.file}>
                                    <div style={styles.info}>
                    <span style={styles.size}>
                      {formatFileSize(acceptedFile.size)}
                    </span>
                                        <span style={styles.name}>{acceptedFile.name}</span>
                                    </div>
                                    <div style={styles.progressBar}>
                                        <ProgressBar />
                                    </div>
                                    <div
                                        onClick={() => setResults([])}
                                        {...getRemoveFileProps()}
                                        style={styles.remove}
                                        onMouseOver={(event: Event) => {
                                            event.preventDefault();
                                            setRemoveHoverColor(REMOVE_HOVER_COLOR_LIGHT);
                                        }}
                                        onMouseOut={(event: Event) => {
                                            event.preventDefault();
                                            setRemoveHoverColor(DEFAULT_REMOVE_HOVER_COLOR);
                                        }}
                                    >
                                        <Remove color={removeHoverColor} />
                                    </div>
                                </div>
                            </>
                        ) : (
                            'Нажмите или перетащите файл .csv'
                        )}
                    </div>
                    {results.length > 0 &&
                        <main className="converter">
                            <div className="converter__search">
                                <input
                                    className="converter__search-text"
                                    type="text"
                                    placeholder="Фамилия..."
                                    value={searchQuery}
                                    onChange={handleInputChange}
                                    name='fio'
                                    autoFocus={true}
                                />
                                <label className={searchQuery === "" ? "converter__search-delete" : "converter__search-delete converter__search-delete--visible"} onClick={() => setSearchQuery("")} htmlFor="fio">x</label>
                                <input
                                    className="converter__search-text"
                                    type="date"
                                    onChange={handleInputDateChange}
                                />
                                <button className="converter__search-xlsx" onClick={xport}><b>Скачать в Excel</b></button>
                            </div>
                            <table className="converter_table" ref={tbl}>
                                <thead>
                                <tr>
                                    <th>Дата</th>
                                    <th>День недели</th>
                                    <th className="converter_table-fio">ФИО</th>
                                    <th>Вход</th>
                                    <th>Выход</th>
                                </tr>
                                </thead>
                                <tbody>
                                {finalSort(filteredItems).map(el =>{
                                        return (
                                            <tr key={nanoid()}>
                                                <td>{dayjs(el.date).format('DD.MM.YYYY')}</td>
                                                <td style={dayjs(el.date).format('dd') === "сб" || dayjs(el.date).format('dd') === "вс" ? {color: "red"} : {color: "black"}}>{dayjs(el.date).format('dd')}</td>
                                                <td className="converter_table-fio">{el.name}</td>
                                                <td>{el.enter === "-" ? "-" :dayjs(el.enter).format("HH:mm")}</td>
                                                <td>{el.exit === "-" ? "-" :dayjs(el.exit).format("HH:mm")}</td>
                                            </tr>
                                        )
                                }

                                )}
                                </tbody>
                            </table>
                        </main>
                    }
                </>
            )}
        </CSVReader>
    );
}

export default CSVReader;