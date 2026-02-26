import React, { useState, useRef } from 'react';
import * as XLSX from 'xlsx';

interface Student {
  timestamp: string;
  studentId: string;
  name: string;
  choices: {
    term1Tue: string[];
    term1Thu: string[];
    term2Tue: string[];
    term2Thu: string[];
  };
  assigned: {
    term1Tue: string | null;
    term1Thu: string | null;
    term2Tue: string | null;
    term2Thu: string | null;
  };
}

const MAX_CAPACITY = 20;

export default function ProgramAssignment() {
  const [results, setResults] = useState<Student[]>([]);
  const [isProcessing, setIsProcessing] = useState<boolean>(false);
  const [viewMode, setViewMode] = useState<'summary' | 'grouped'>('summary');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileUpload = (event: React.ChangeEvent<HTMLInputElement>) => {
    const file = event.target.files?.[0];
    if (!file) return;

    setIsProcessing(true);

    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = e.target?.result;
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const worksheet = workbook.Sheets[firstSheetName];
        
        const jsonData = XLSX.utils.sheet_to_json<any[]>(worksheet, { header: 1 });
        const dataRows = jsonData.slice(2).filter((row) => row && row[2]);

        const parsedStudents: Student[] = dataRows.map((row) => ({
          timestamp: row[0] || '',
          studentId: String(row[2] || ''),
          name: row[3] || '',
          choices: {
            term1Tue: [row[4], row[5], row[6]].map((s) => String(s || '').trim()).filter(Boolean),
            term1Thu: [row[7], row[8], row[9]].map((s) => String(s || '').trim()).filter(Boolean),
            term2Tue: [row[10], row[11], row[12]].map((s) => String(s || '').trim()).filter(Boolean),
            term2Thu: [row[13], row[14], row[15]].map((s) => String(s || '').trim()).filter(Boolean),
          },
          assigned: {
            term1Tue: null,
            term1Thu: null,
            term2Tue: null,
            term2Thu: null,
          },
        }));

        assignPrograms(parsedStudents);
      } catch (error) {
        alert("엑셀 파일을 읽는 중 오류가 발생했습니다.");
        setIsProcessing(false);
      }
    };
    reader.readAsArrayBuffer(file);
  };

  const assignPrograms = (students: Student[]) => {
    const shuffledStudents = [...students].sort(() => Math.random() - 0.5);

    const counts: Record<string, Record<string, number>> = {
      term1Tue: {}, term1Thu: {}, term2Tue: {}, term2Thu: {},
    };
    let sharedThuModumbukCount = 0; 

    const slots = ['term1Tue', 'term1Thu', 'term2Tue', 'term2Thu'] as const;

    const isAvailable = (slot: keyof Student['choices'], program: string) => {
      // 목요일 프로그램의 경우 모듬북과 사물놀이 통합 로직
      if (program === '모듬북과 사물놀이' && (slot === 'term1Thu' || slot === 'term2Thu')) {
        return sharedThuModumbukCount < MAX_CAPACITY;
      }
      return (counts[slot][program] || 0) < MAX_CAPACITY;
    };

    const assignStudent = (student: Student, slot: keyof Student['choices'], program: string) => {
      if (program === '모듬북과 사물놀이' && (slot === 'term1Thu' || slot === 'term2Thu')) {
        student.assigned.term1Thu = program;
        student.assigned.term2Thu = program;
        sharedThuModumbukCount++;
      } else {
        student.assigned[slot] = program;
        counts[slot][program] = (counts[slot][program] || 0) + 1;
      }
    };

    for (let choiceIdx = 0; choiceIdx < 3; choiceIdx++) {
      for (const slot of slots) {
        for (const student of shuffledStudents) {
          if (student.assigned[slot] !== null) continue;
          const desiredProgram = student.choices[slot][choiceIdx];
          if (!desiredProgram) continue;

          if (isAvailable(slot, desiredProgram)) {
            assignStudent(student, slot, desiredProgram);
          }
        }
      }
    }

    shuffledStudents.forEach((student) => {
      slots.forEach((slot) => {
        if (student.assigned[slot] === null) {
          student.assigned[slot] = '미배정(정원초과)';
        }
      });
    });

    const sortedResults = shuffledStudents.sort((a, b) => 
      a.studentId.localeCompare(b.studentId, undefined, { numeric: true })
    );

    setResults(sortedResults);
    setIsProcessing(false);
  };

  const slotInfo = [
    { key: 'term1Tue' as const, name: '1기 화요일' },
    { key: 'term1Thu' as const, name: '1기 목요일' },
    { key: 'term2Tue' as const, name: '2기 화요일' },
    { key: 'term2Thu' as const, name: '2기 목요일' },
  ];

  const downloadPreAssignmentExcel = () => {
    if (results.length === 0) return;
    const workbook = XLSX.utils.book_new();

    slotInfo.forEach(slot => {
      const programGroups: Record<string, { priority: string, id: string, name: string }[]> = {};
      results.forEach(student => {
        student.choices[slot.key].forEach((program, idx) => {
          if (program) {
            if (!programGroups[program]) programGroups[program] = [];
            programGroups[program].push({ priority: `${idx + 1}지망`, id: student.studentId, name: student.name });
          }
        });
      });

      const aoa: any[][] = [];
      const sortedPrograms = Object.keys(programGroups).sort();
      sortedPrograms.forEach(program => {
        aoa.push([`■ 프로그램: ${program}`]);
        aoa.push(['지망순위', '학번', '이름']);
        const students = programGroups[program].sort((a, b) => {
          if (a.priority !== b.priority) return a.priority.localeCompare(b.priority);
          return a.id.localeCompare(b.id);
        });
        students.forEach(s => aoa.push([s.priority, s.id, s.name]));
        aoa.push([]);
      });

      const worksheet = XLSX.utils.aoa_to_sheet(aoa);
      worksheet['!cols'] = [{ wch: 15 }, { wch: 15 }, { wch: 15 }];
      XLSX.utils.book_append_sheet(workbook, worksheet, `${slot.name} 지원자`);
    });
    XLSX.writeFile(workbook, "프로그램_지원자명단(배정전).xlsx");
  };

  const downloadPostAssignmentExcel = () => {
    if (results.length === 0) return;
    const workbook = XLSX.utils.book_new();

    slotInfo.forEach(slot => {
      const programGroups: Record<string, { id: string, name: string }[]> = {};
      results.forEach(student => {
        const assignedProgram = student.assigned[slot.key];
        if (assignedProgram) {
          if (!programGroups[assignedProgram]) programGroups[assignedProgram] = [];
          programGroups[assignedProgram].push({ id: student.studentId, name: student.name });
        }
      });

      const aoa: any[][] = [];
      const sortedPrograms = Object.keys(programGroups).sort();
      sortedPrograms.forEach(program => {
        aoa.push([`■ 프로그램: ${program}`]);
        aoa.push(['번호', '학번', '이름', '비고(출석체크 등)']);
        const students = programGroups[program].sort((a, b) => a.id.localeCompare(b.id));
        students.forEach((s, idx) => aoa.push([idx + 1, s.id, s.name, '']));
        aoa.push([]); aoa.push([]);
      });

      const worksheet = XLSX.utils.aoa_to_sheet(aoa);
      worksheet['!cols'] = [{ wch: 8 }, { wch: 15 }, { wch: 15 }, { wch: 25 }];
      XLSX.utils.book_append_sheet(workbook, worksheet, `${slot.name} 출석부`);
    });
    XLSX.writeFile(workbook, "프로그램_출석부(배정후).xlsx");
  };

  const renderGroupedView = () => {
    return (
      <div style={styles.groupedContainer}>
        {slotInfo.map(slot => {
          const programGroups: Record<string, Student[]> = {};
          results.forEach(student => {
            const prog = student.assigned[slot.key];
            if (prog) {
              if (!programGroups[prog]) programGroups[prog] = [];
              programGroups[prog].push(student);
            }
          });

          const sortedPrograms = Object.keys(programGroups).sort();

          return (
            <div key={slot.key} style={styles.slotCard}>
              <h3 style={styles.slotTitle}>📅 {slot.name}</h3>
              <div style={styles.programGrid}>
                {sortedPrograms.map(prog => (
                  <div key={prog} style={styles.programBlock}>
                    <h4 style={styles.programName}>
                      ■ {prog} <span style={styles.countBadge}>{programGroups[prog].length}명</span>
                    </h4>
                    <table style={styles.smallTable}>
                      <thead>
                        <tr>
                          <th style={styles.thSmall}>번호</th>
                          <th style={styles.thSmall}>학번</th>
                          <th style={styles.thSmall}>이름</th>
                        </tr>
                      </thead>
                      <tbody>
                        {programGroups[prog]
                          .sort((a, b) => a.studentId.localeCompare(b.studentId))
                          .map((s, idx) => (
                          <tr key={s.studentId} style={idx % 2 === 0 ? styles.trEven : styles.trOdd}>
                            <td style={styles.tdCenter}>{idx + 1}</td>
                            <td style={styles.tdCenter}>{s.studentId}</td>
                            <td style={styles.tdCenter}>{s.name}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                ))}
              </div>
            </div>
          );
        })}
      </div>
    );
  };

  return (
    <div style={styles.pageWrapper}>
      <div style={styles.container}>
        <div style={styles.header}>
          <h1 style={styles.title}>🏫 자유학기제 배정 시스템</h1>
          <p style={styles.subtitle}>주제선택 프로그램 설문조사 결과를 바탕으로 학생들을 자동으로 배정합니다.</p>
        </div>
        
        <div style={styles.uploadBox} onClick={() => fileInputRef.current?.click()}>
          <div style={styles.uploadIcon}>📁</div>
          <h3 style={styles.uploadTitle}>이곳을 클릭하여 엑셀(.xlsx) 파일을 업로드하세요</h3>
          <p style={styles.uploadDesc}>설문조사 응답 결과가 담긴 원본 엑셀 파일을 선택해주세요.</p>
          <input 
            type="file" 
            accept=".xlsx, .xls" 
            onChange={handleFileUpload} 
            disabled={isProcessing}
            ref={fileInputRef}
            style={{ display: 'none' }}
          />
        </div>

        {results.length > 0 && (
          <div style={styles.resultContainer}>
            <div style={styles.resultHeader}>
              <div>
                <h2 style={styles.resultTitle}>✅ 배정 완료 <span style={styles.badge}>{results.length}명</span></h2>
                <div style={styles.tabContainer}>
                  <button 
                    style={viewMode === 'summary' ? styles.tabActive : styles.tabInactive}
                    onClick={() => setViewMode('summary')}
                  >
                    👤 전체 학생 요약 보기
                  </button>
                  <button 
                    style={viewMode === 'grouped' ? styles.tabActive : styles.tabInactive}
                    onClick={() => setViewMode('grouped')}
                  >
                    📋 프로그램별 명단 보기
                  </button>
                </div>
              </div>
              
              <div style={styles.buttonGroup}>
                <button onClick={downloadPreAssignmentExcel} style={styles.downloadButtonPre}>
                  📋 지원자 명단 다운로드(배정 전)
                </button>
                <button onClick={downloadPostAssignmentExcel} style={styles.downloadButtonPost}>
                  📥 출석부 다운로드(배정 후)
                </button>
              </div>
            </div>

            {viewMode === 'summary' ? (
              <div style={styles.tableWrapper}>
                <table style={styles.table}>
                  <thead>
                    <tr>
                      <th style={styles.th}>학번</th>
                      <th style={styles.th}>이름</th>
                      <th style={styles.th}>1기 화요일</th>
                      <th style={styles.th}>1기 목요일</th>
                      <th style={styles.th}>2기 화요일</th>
                      <th style={styles.th}>2기 목요일</th>
                    </tr>
                  </thead>
                  <tbody>
                    {results.map((student, idx) => (
                      <tr key={idx} style={idx % 2 === 0 ? styles.trEven : styles.trOdd}>
                        <td style={styles.tdCenter}>{student.studentId}</td>
                        <td style={styles.tdCenter}>{student.name}</td>
                        <td style={getTdStyle(student.assigned.term1Tue)}>{student.assigned.term1Tue}</td>
                        <td style={getTdStyle(student.assigned.term1Thu)}>{student.assigned.term1Thu}</td>
                        <td style={getTdStyle(student.assigned.term2Tue)}>{student.assigned.term2Tue}</td>
                        <td style={getTdStyle(student.assigned.term2Thu)}>{student.assigned.term2Thu}</td>
                      </tr>
                    ))}
                  </tbody>
                </table>
              </div>
            ) : (
               renderGroupedView()
            )}
          </div>
        )}
      </div>
    </div>
  );
}

const styles: Record<string, React.CSSProperties> = {
  pageWrapper: {
    display: 'flex',
    justifyContent: 'center',
    alignItems: 'flex-start',
    minHeight: '100vh',
    width: '100vw',  // 화면 가로를 꽉 채우도록 변경
    backgroundColor: '#F3F4F6',
    padding: '40px 20px',
    boxSizing: 'border-box',
    overflowX: 'hidden' // 가로 스크롤 방지
  },
  container: { 
    width: '100%', 
    maxWidth: '100%', // 최대 너비 제한 해제 (화면에 꽉 차게)
    padding: '40px', 
    fontFamily: '"Pretendard", "Noto Sans KR", sans-serif', 
    color: '#333', 
    backgroundColor: '#ffffff', 
    borderRadius: '16px', 
    boxShadow: '0 10px 40px rgba(0, 0, 0, 0.08)',
    boxSizing: 'border-box'
  },
  header: { textAlign: 'center', marginBottom: '40px' },
  title: { fontSize: '28px', fontWeight: 'bold', color: '#1a1a1a', margin: '0 0 10px 0' },
  subtitle: { fontSize: '16px', color: '#666', margin: 0 },
  uploadBox: { border: '2px dashed #4F46E5', backgroundColor: '#F8FAFC', borderRadius: '12px', padding: '50px 20px', textAlign: 'center', cursor: 'pointer', transition: 'all 0.2s ease', marginBottom: '40px' },
  uploadIcon: { fontSize: '48px', marginBottom: '15px' },
  uploadTitle: { fontSize: '18px', fontWeight: '600', color: '#374151', margin: '0 0 8px 0' },
  uploadDesc: { fontSize: '14px', color: '#6B7280', margin: 0 },
  resultContainer: { marginTop: '20px' },
  resultHeader: { display: 'flex', justifyContent: 'space-between', alignItems: 'flex-end', marginBottom: '20px', flexWrap: 'wrap', gap: '15px' },
  resultTitle: { fontSize: '22px', fontWeight: 'bold', display: 'flex', alignItems: 'center', gap: '10px', margin: '0 0 15px 0' },
  badge: { backgroundColor: '#EEF2FF', color: '#4F46E5', padding: '4px 12px', borderRadius: '20px', fontSize: '14px', fontWeight: '600' },
  
  tabContainer: { display: 'flex', gap: '10px', backgroundColor: '#F3F4F6', padding: '4px', borderRadius: '8px', display: 'inline-flex' },
  tabActive: { backgroundColor: '#ffffff', color: '#4F46E5', border: 'none', padding: '8px 16px', borderRadius: '6px', fontSize: '14px', fontWeight: 'bold', boxShadow: '0 2px 4px rgba(0,0,0,0.05)', cursor: 'pointer' },
  tabInactive: { backgroundColor: 'transparent', color: '#6B7280', border: 'none', padding: '8px 16px', borderRadius: '6px', fontSize: '14px', fontWeight: '600', cursor: 'pointer' },
  
  buttonGroup: { display: 'flex', gap: '10px', marginBottom: '5px' },
  downloadButtonPre: { backgroundColor: '#10B981', color: 'white', border: 'none', padding: '10px 16px', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer', boxShadow: '0 4px 6px rgba(16, 185, 129, 0.2)', transition: 'background-color 0.2s' },
  downloadButtonPost: { backgroundColor: '#4F46E5', color: 'white', border: 'none', padding: '10px 16px', borderRadius: '8px', fontSize: '14px', fontWeight: '600', cursor: 'pointer', boxShadow: '0 4px 6px rgba(79, 70, 229, 0.2)', transition: 'background-color 0.2s' },
  
  tableWrapper: { overflowX: 'auto', borderRadius: '12px', border: '1px solid #E5E7EB', width: '100%' },
  table: { width: '100%', borderCollapse: 'collapse', textAlign: 'center', backgroundColor: 'white' },
  th: { backgroundColor: '#F9FAFB', color: '#374151', padding: '16px', fontSize: '15px', fontWeight: '600', borderBottom: '2px solid #E5E7EB', minWidth: '100px' },
  tdCenter: { padding: '14px 16px', fontSize: '14px', color: '#4B5563', borderBottom: '1px solid #E5E7EB', textAlign: 'center' },
  trEven: { backgroundColor: '#ffffff' },
  trOdd: { backgroundColor: '#F9FAFB' },
  
  groupedContainer: { display: 'flex', flexDirection: 'column', gap: '30px' },
  slotCard: { backgroundColor: '#F9FAFB', borderRadius: '12px', padding: '20px', border: '1px solid #E5E7EB' },
  slotTitle: { fontSize: '20px', fontWeight: 'bold', color: '#1F2937', margin: '0 0 20px 0', borderBottom: '2px solid #E5E7EB', paddingBottom: '10px' },
  programGrid: { 
    display: 'grid', 
    gridTemplateColumns: 'repeat(auto-fill, minmax(320px, 1fr))', 
    gap: '20px', 
    justifyContent: 'flex-start' // 모니터 넓을 때 넓게 퍼지도록 변경
  },
  programBlock: { backgroundColor: '#ffffff', borderRadius: '8px', padding: '15px', border: '1px solid #E5E7EB', boxShadow: '0 2px 4px rgba(0,0,0,0.02)' },
  programName: { fontSize: '16px', fontWeight: 'bold', color: '#4F46E5', margin: '0 0 10px 0', display: 'flex', justifyContent: 'space-between', alignItems: 'center' },
  countBadge: { backgroundColor: '#EEF2FF', color: '#4F46E5', padding: '2px 8px', borderRadius: '12px', fontSize: '12px' },
  smallTable: { width: '100%', borderCollapse: 'collapse', textAlign: 'center' },
  thSmall: { backgroundColor: '#F3F4F6', color: '#374151', padding: '8px', fontSize: '13px', fontWeight: '600', borderBottom: '1px solid #E5E7EB' },
};

const getTdStyle = (program: string | null): React.CSSProperties => ({
  ...styles.tdCenter,
  color: program === '미배정(정원초과)' ? '#EF4444' : '#111827',
  fontWeight: program === '미배정(정원초과)' ? 'bold' : '500',
  backgroundColor: program === '미배정(정원초과)' ? '#FEF2F2' : 'transparent',
});