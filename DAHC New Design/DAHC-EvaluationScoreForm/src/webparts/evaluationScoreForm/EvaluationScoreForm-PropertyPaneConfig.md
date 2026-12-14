EvaluationScoreForm
Description
Group Name
Description Field
Form header HTML
<div class="eval-header-card dahc-cards">
  <div class="eval-header-main">
    <div class="eval-header-left">
      <div class="eval-name-id">
        <span class="eval-value employee-name" data-bind="EmployeeName">-</span>
        <span class="eval-label employee-id" data-bind="EmployeeId">-</span>
      </div>
      <div class="eval-job-title" data-bind="JobTitle">-</div>
    </div>
    
    <div class="eval-header-right">
      <div class="eval-header-item">
        <div class="eval-label">DEPARTMENT</div>
        <div class="eval-value" data-bind="EvaluatorDepartment">-</div>
      </div>
      <div class="eval-header-item">
        <div class="eval-label">EVAL. DATE</div>
        <div class="eval-value" data-bind="EvaluationDate">-</div>
      </div>
      <div class="eval-header-item">
        <div class="eval-label">EVALUATOR</div>
        <div class="eval-value" data-bind="EvaluatorName">-</div>
      </div>
    </div>
  </div>
</div>

<div class="dahc-cards" style="margin-top: 12px;">
  <div class="card-body" style="padding: 14px 16px;">
    <div style="text-align:left; font-weight: 600; margin-bottom: 8px; color: #002F70;">
      Assessment Details
    </div>

    <div style="font-size: 13px; color: #002F70; margin-bottom: 10px;">
      The interviewer should assess the employee's behavioral and technical competencies, to confirm that he / she satisfactorily meets:
    </div>

    <div style="font-size: 13px; color: #002F70;">
      <div>- Job description requirements and qualifications</div>
      <div>- Department requirements</div>
    </div>
  </div>
</div>

Form body HTML
<form>
  <div class="accordion" id="evaluationAccordion">

    <div class="accordion-item question-type-managerial">
      <h2 class="accordion-header" id="headingManagerial">
        <button class="accordion-button" type="button" data-bs-toggle="collapse" data-bs-target="#collapseManagerial" aria-expanded="true" aria-controls="collapseManagerial">
          <div class="accordion-header-content">
            <div class="accordion-header-left">
              <div class="accordion-title">Behavioral Competencies</div>
              <div class="accordion-subtitle">Behavioral and interpersonal skills applicable across all roles</div>
            </div>
            <div class="accordion-header-right">
              <span class="score-pill" data-score-summary></span>
            </div>
          </div>
        </button>
      </h2>
      <div id="collapseManagerial" class="accordion-collapse collapse show" aria-labelledby="headingManagerial" data-bs-parent="#evaluationAccordion">
        <div class="accordion-body">
          <!-- Competency Card 1 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC1">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Evoke and transmit positive energy</h3>
            <div class="competency-indicators" data-indicators="Confidence in their abilities|Self-development|Accept challenges|Share knowledge & experience|Proactive|Teamwork">
              <div class="indicator-item">Confidence in their abilities</div>
              <div class="indicator-item">Self-development</div>
              <div class="indicator-item">Accept challenges</div>
              <div class="indicator-item indicator-hidden">Share knowledge & experience</div>
              <div class="indicator-item indicator-hidden">Proactive</div>
              <div class="indicator-item indicator-hidden">Teamwork</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC1" id="Score1" value="" required />
              <div class="score-button-group" data-score-field="BC1">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 2 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC2">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Community Focus and responsive to it's needs</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Establish broad relationships (professional & personal level)</div>
              <div class="indicator-item">Understands & meets patient needs</div>
              <div class="indicator-item">Assist others beyond call of duty</div>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC2" id="Score2" value="" required />
              <div class="score-button-group" data-score-field="BC2">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 3 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC3">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Excellence in Execution</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Setting priorities</div>
              <div class="indicator-item">Accepts responsibilities</div>
              <div class="indicator-item">Finds radical solutions</div>
              <div class="indicator-item indicator-hidden">Time & resource management</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC3" id="Score3" value="" required />
              <div class="score-button-group" data-score-field="BC3">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>
              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 4 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC4">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Effective Communication</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Listening skills</div>
              <div class="indicator-item">Tone & body Language</div>
              <div class="indicator-item">Flow of information</div>
              <div class="indicator-item indicator-hidden">Presenting information</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC4" id="Score4" value="" required />
              <div class="score-button-group" data-score-field="BC4">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 5 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC5">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Creativity and Innovation</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Open-minded</div>
              <div class="indicator-item">Research & comparisons</div>
              <div class="indicator-item">New ideas and suggestions</div>
              <div class="indicator-item indicator-hidden">Exchange ideas & best practices</div>
              <div class="indicator-item indicator-hidden">Support technology</div>
              <button type="button" class="indicator-toggle">+2 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC5" id="Score5" value="" required />
              <div class="score-button-group" data-score-field="BC5">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 6 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC6">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Financial Awareness</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Cost-effective methods</div>
              <div class="indicator-item">Aware of latest laws and regulations</div>
              <div class="indicator-item">New cost-saving ideas</div>
              <div class="indicator-item indicator-hidden">Financial standards & reports</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC6" id="Score6" value="" required />
              <div class="score-button-group" data-score-field="BC6">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 7 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC7">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Organizational Understanding</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Up to date with job policies and procedures</div>
              <div class="indicator-item">Understands section/department operations</div>
              <div class="indicator-item">Understands rules and regulations</div>
              <div class="indicator-item indicator-hidden">Understands department services/products</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC7" id="Score7" value="" required />
              <div class="score-button-group" data-score-field="BC7">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 8 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC8">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Leadership (Mandatory)</div>
            </div>
            <h3 class="competency-title">Leading and Inspiring Others</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Clear directions</div>
              <div class="indicator-item">Monitors work progress</div>
              <div class="indicator-item">Lead by example</div>
              <div class="indicator-item indicator-hidden">Role model for others</div>
              <div class="indicator-item indicator-hidden">Provide constructive feedback</div>
              <button type="button" class="indicator-toggle">+2 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC8" id="Score8" value="" required />
              <div class="score-button-group" data-score-field="BC8">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 9 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC9">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Leadership (Mandatory)</div>
            </div>
            <h3 class="competency-title">Enabling Change</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Support initiatives</div>
              <div class="indicator-item">Sponsors change</div>
              <div class="indicator-item">Responds positively to changes</div>
              <div class="indicator-item indicator-hidden">Overcomes resistance</div>
              <div class="indicator-item indicator-hidden">Lead the change process</div>
              <button type="button" class="indicator-toggle">+2 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC9" id="Score9" value="" required />
              <div class="score-button-group" data-score-field="BC9">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 10 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC10">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Leadership (Additional)</div>
            </div>
            <h3 class="competency-title">Developing People</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Provide constructive feedback</div>
              <div class="indicator-item">Coach employees</div>
              <div class="indicator-item">Accessible & available for support</div>
              <div class="indicator-item indicator-hidden">Increase delegation</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC10" id="Score10" value="" required />
              <div class="score-button-group" data-score-field="BC10">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 11 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC11">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Leadership (Additional)</div>
            </div>
            <h3 class="competency-title">Strategic Thinking</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Reach strategic outcomes</div>
              <div class="indicator-item">Comprehends strategic directions</div>
              <div class="indicator-item">Monitors key milestones</div>
              <div class="indicator-item indicator-hidden">Encourages participation in planning</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC11" id="Score11" value="" required />
              <div class="score-button-group" data-score-field="BC11">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>

          <!-- Competency Card 12 -->
          <div class="competency-card question-type-managerial" data-competency-id="BC12">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Leadership (Additional)</div>
            </div>
            <h3 class="competency-title">Business Judgement</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Make significant decisions</div>
              <div class="indicator-item">Influence major initiatives</div>
              <div class="indicator-item">Recognizes levels of authority</div>
              <div class="indicator-item indicator-hidden">Decisive</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC12" id="Score12" value="" required />
              <div class="score-button-group" data-score-field="BC12">
                <button type="button" class="score-btn score-low" data-value="1"><span class="score-label">1<br>Below</span></button>
                <button type="button" class="score-btn score-low" data-value="2"><span class="score-label">2<br>Developing</span></button>
                <button type="button" class="score-btn score-medium" data-value="3"><span class="score-label">3<br>Meets</span></button>
                <button type="button" class="score-btn score-high" data-value="4"><span class="score-label">4<br>Exceeds</span></button>
                <button type="button" class="score-btn score-high" data-value="5"><span class="score-label">5<br>Outstanding</span></button>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div class="accordion-item question-type-professional">
      <h2 class="accordion-header" id="headingProfessional">
        <button class="accordion-button" type="button" data-bs-toggle="collapse" data-bs-target="#collapseProfessional" aria-expanded="true" aria-controls="collapseProfessional">
          <div class="accordion-header-content">
            <div class="accordion-header-left">
              <div class="accordion-title">
                <svg width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-right: 8px; vertical-align: middle;">
                  <path d="M13.3337 16.668V3.33464C13.3337 2.89261 13.1581 2.46868 12.8455 2.15612C12.5329 1.84356 12.109 1.66797 11.667 1.66797H8.33366C7.89163 1.66797 7.46771 1.84356 7.15515 2.15612C6.84259 2.46868 6.66699 2.89261 6.66699 3.33464V16.668" stroke="#002F70" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                  <path d="M16.667 5H3.33366C2.41318 5 1.66699 5.74619 1.66699 6.66667V15C1.66699 15.9205 2.41318 16.6667 3.33366 16.6667H16.667C17.5875 16.6667 18.3337 15.9205 18.3337 15V6.66667C18.3337 5.74619 17.5875 5 16.667 5Z" stroke="#002F70" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                </svg>
                Professional Competencies
              </div>
              <div class="accordion-subtitle">Behavioral and interpersonal skills applicable across all roles</div>
            </div>
            <div class="accordion-header-right">
              <span class="score-pill" data-score-summary></span>
            </div>
          </div>
        </button>
      </h2>
      <div id="collapseProfessional" class="accordion-collapse collapse show" aria-labelledby="headingProfessional" data-bs-parent="#evaluationAccordion">
        <div class="accordion-body">
          <!-- Competency Card 1 -->
          <div class="competency-card question-type-professional" data-competency-id="BC1">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Evoke and transmit positive energy</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Confidence in their abilities</div>
              <div class="indicator-item">Self-development</div>
              <div class="indicator-item">Accept challenges</div>
              <div class="indicator-item indicator-hidden">Share knowledge & experience</div>
              <div class="indicator-item indicator-hidden">Proactive</div>
              <div class="indicator-item indicator-hidden">Teamwork</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC1" id="Score1" value="" required />
              <div class="score-button-group" data-score-field="BC1">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 2 -->
          <div class="competency-card question-type-professional" data-competency-id="BC2">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Community Focus and responsive to it's needs</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Establish broad relationships (professional & personal level)</div>
              <div class="indicator-item">Understands & meets patient needs</div>
              <div class="indicator-item">Assist others beyond call of duty</div>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC2" id="Score2" value="" required />
              <div class="score-button-group" data-score-field="BC2">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 3 -->
          <div class="competency-card question-type-professional" data-competency-id="BC3">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Mandatory</div>
            </div>
            <h3 class="competency-title">Excellence in Execution</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Setting priorities</div>
              <div class="indicator-item">Accepts responsibilities</div>
              <div class="indicator-item">Finds radical solutions</div>
              <div class="indicator-item indicator-hidden">Time & resource management</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC3" id="Score3" value="" required />
              <div class="score-button-group" data-score-field="BC3">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 4 -->
          <div class="competency-card question-type-professional" data-competency-id="BC4">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Effective Communication</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Listening skills</div>
              <div class="indicator-item">Tone & body Language</div>
              <div class="indicator-item">Flow of information</div>
              <div class="indicator-item indicator-hidden">Presenting information</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC4" id="Score4" value="" required />
              <div class="score-button-group" data-score-field="BC4">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 5 -->
          <div class="competency-card question-type-professional" data-competency-id="BC5">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Creativity and Innovation</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Open-minded</div>
              <div class="indicator-item">Research & comparisons</div>
              <div class="indicator-item">New ideas and suggestions</div>
              <div class="indicator-item indicator-hidden">Exchange ideas & best practices</div>
              <div class="indicator-item indicator-hidden">Support technology</div>
              <button type="button" class="indicator-toggle">+2 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC5" id="Score5" value="" required />
              <div class="score-button-group" data-score-field="BC5">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 6 -->
          <div class="competency-card question-type-professional" data-competency-id="BC6">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Financial Awareness</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Cost-effective methods</div>
              <div class="indicator-item">Aware of latest laws and regulations</div>
              <div class="indicator-item">New cost-saving ideas</div>
              <div class="indicator-item indicator-hidden">Financial standards & reports</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC6" id="Score6" value="" required />
              <div class="score-button-group" data-score-field="BC6">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>


          <!-- Competency Card 7 -->
          <div class="competency-card question-type-professional" data-competency-id="BC7">
            <div class="competency-header">
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
              <div class="competency-pill">Core Additional</div>
            </div>
            <h3 class="competency-title">Organizational Understanding</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Up to date with job policies and procedures</div>
              <div class="indicator-item">Understands section/department operations</div>
              <div class="indicator-item">Understands rules and regulations</div>
              <div class="indicator-item indicator-hidden">Understands department services/products</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC7" id="Score7" value="" required />
              <div class="score-button-group" data-score-field="BC7">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div class="accordion-item question-type-physician">
      <h2 class="accordion-header" id="headingPhysician">
        <button class="accordion-button" type="button" data-bs-toggle="collapse" data-bs-target="#collapsePhysician" aria-expanded="true" aria-controls="collapsePhysician">
          <div class="accordion-header-content">
            <div class="accordion-header-left">
              <div class="accordion-title">Physician Interview Assessment</div>
              <div class="accordion-subtitle">Professional competencies for physician roles</div>
            </div>
            <div class="accordion-header-right">
              <span class="score-pill" data-score-summary></span>
            </div>
          </div>
        </button>
      </h2>
      <div id="collapsePhysician" class="accordion-collapse collapse show" aria-labelledby="headingPhysician" data-bs-parent="#evaluationAccordion">
        <div class="accordion-body">
          <!-- Competency Card 1 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore1">
            <div class="competency-header">
              <div class="competency-pill">Patient First</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Patient-Centered Care</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Holistic, safe and quality patient care</div>
              <div class="indicator-item">Patient-centered care with empathy and compassion</div>
              <div class="indicator-item">Multi-disciplinary team collaboration</div>
              <div class="indicator-item indicator-hidden">Health promotion and awareness campaigns</div>
              <div class="indicator-item indicator-hidden">Patient education and informed choices</div>
              <div class="indicator-item indicator-hidden">Value-based care delivery</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC1" id="PhScore1" value="" required />
              <div class="score-button-group" data-score-field="BC1">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 2 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore2">
            <div class="competency-header">
              <div class="competency-pill">Respect</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Professionalism (Emotional and Cultural Intelligence)</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Ethical principles and diverse patient populations</div>
              <div class="indicator-item">Emotional intelligence and self-management</div>
              <div class="indicator-item">Culturally competent care</div>
              <div class="indicator-item indicator-hidden">Alignment with Dubai Health standards</div>
              <div class="indicator-item indicator-hidden">Patient safety and cooperation</div>
              <div class="indicator-item indicator-hidden">Professional duties and responsibilities</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC2" id="PhScore2" value="" required />
              <div class="score-button-group" data-score-field="BC2">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 3 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore3">
            <div class="competency-header">
              <div class="competency-pill">Excellence</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Practice-Based Learning & Improvement</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Accountability and high results</div>
              <div class="indicator-item">Cross-functional team leadership</div>
              <div class="indicator-item">Goal achievement and quality standards</div>
              <div class="indicator-item indicator-hidden">Evidence-based best practices</div>
              <div class="indicator-item indicator-hidden">KPI monitoring and evaluation</div>
              <div class="indicator-item indicator-hidden">Regulatory compliance and accreditation</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC3" id="PhScore3" value="" required />
              <div class="score-button-group" data-score-field="BC3">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 4 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore4">
            <div class="competency-header">
              <div class="competency-pill">Teamwork</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Teamwork</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Effective collaboration across teams</div>
              <div class="indicator-item">Diversity as an asset</div>
              <div class="indicator-item">Equal treatment and team spirit</div>
              <div class="indicator-item indicator-hidden">Active participation and contribution</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC4" id="PhScore4" value="" required />
              <div class="score-button-group" data-score-field="BC4">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 5 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore5">
            <div class="competency-header">
              <div class="competency-pill">Integrity</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Systems-Based Practice (Ethical Behaviour and Integrity)</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Ethical and fair behavior</div>
              <div class="indicator-item">Health system awareness and coordination</div>
              <div class="indicator-item">Self-regulation and accountability</div>
              <div class="indicator-item indicator-hidden">Professional practice monitoring</div>
              <div class="indicator-item indicator-hidden">Confidentiality and ethical practice</div>
              <button type="button" class="indicator-toggle">+2 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC5" id="PhScore5" value="" required />
              <div class="score-button-group" data-score-field="BC5">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 6 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore6">
            <div class="competency-header">
              <div class="competency-pill">Empathy</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Empathy (Empathy & Customer Centricity)</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Dignity and confidentiality</div>
              <div class="indicator-item">Compassionate care</div>
              <div class="indicator-item">Fairness and non-discrimination</div>
              <div class="indicator-item indicator-hidden">Emotional recognition and reflection</div>
              <div class="indicator-item indicator-hidden">Cultural sensitivity and responsiveness</div>
              <div class="indicator-item indicator-hidden">Trust and kindness</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC6" id="PhScore6" value="" required />
              <div class="score-button-group" data-score-field="BC6">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 7 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore7">
            <div class="competency-header">
              <div class="competency-pill">Leadership</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Leadership</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Strategic direction and team motivation</div>
              <div class="indicator-item">Mentorship and leadership development</div>
              <div class="indicator-item">Vision communication and collaboration</div>
              <div class="indicator-item indicator-hidden">Physician engagement in quality and safety</div>
              <div class="indicator-item indicator-hidden">Administrative decision-making</div>
              <div class="indicator-item indicator-hidden">Role model behavior</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC7" id="PhScore7" value="" required />
              <div class="score-button-group" data-score-field="BC7">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 8 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore8">
            <div class="competency-header">
              <div class="competency-pill">Learning</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">In Academic</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Academic leadership roles</div>
              <div class="indicator-item">Educational committee involvement</div>
              <div class="indicator-item">Curriculum and policy development</div>
              <div class="indicator-item indicator-hidden">Professional development activities</div>
              <button type="button" class="indicator-toggle">+1 more indicator</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC8" id="PhScore8" value="" required />
              <div class="score-button-group" data-score-field="BC8">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 9 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore9">
            <div class="competency-header">
              <div class="competency-pill">Discovery</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">In Research</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Research leadership and administration</div>
              <div class="indicator-item">Active research activities</div>
              <div class="indicator-item">Grant management and collaboration</div>
              <div class="indicator-item indicator-hidden">Publications and presentations</div>
              <div class="indicator-item indicator-hidden">Research committee involvement</div>
              <div class="indicator-item indicator-hidden">Research standards development</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC9" id="PhScore9" value="" required />
              <div class="score-button-group" data-score-field="BC9">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 10 -->
          <div class="competency-card question-type-physician" data-competency-id="PhScore10">
            <div class="competency-header">
              <div class="competency-pill">Giving</div>
              <svg class="card-check-icon" width="34" height="34" viewBox="0 0 34 34" fill="none" xmlns="http://www.w3.org/2000/svg">
                <path d="M16.9997 31.1654C24.8237 31.1654 31.1663 24.8227 31.1663 16.9987C31.1663 9.17466 24.8237 2.83203 16.9997 2.83203C9.17564 2.83203 2.83301 9.17466 2.83301 16.9987C2.83301 24.8227 9.17564 31.1654 16.9997 31.1654Z" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                <path d="M12.75 17.0013L15.5833 19.8346L21.25 14.168" stroke="currentColor" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
              </svg>
            </div>
            <h3 class="competency-title">Service Orientation</h3>
            <div class="competency-indicators">
              <div class="indicator-item">Service mindset for patients and communities</div>
              <div class="indicator-item">Community responsibility</div>
              <div class="indicator-item">Equal and nonjudgmental care</div>
              <div class="indicator-item indicator-hidden">Medical knowledge integrity</div>
              <div class="indicator-item indicator-hidden">Uncompensated service</div>
              <div class="indicator-item indicator-hidden">Commitment to healthcare access</div>
              <button type="button" class="indicator-toggle">+3 more indicators</button>
            </div>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="BC10" id="PhScore10" value="" required />
              <div class="score-button-group" data-score-field="BC10">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>
        </div>
      </div>
    </div>

    <div class="accordion-item question-type-managerial question-type-professional">
      <h2 class="accordion-header" id="headingTechnical">
        <button class="accordion-button" type="button" data-bs-toggle="collapse" data-bs-target="#collapseTechnical" aria-expanded="false" aria-controls="collapseTechnical">
          <div class="accordion-header-content">
            <div class="accordion-header-left">
              <div class="accordion-title">
                <svg width="20" height="20" viewBox="0 0 20 20" fill="none" xmlns="http://www.w3.org/2000/svg" style="margin-right: 8px; vertical-align: middle;">
                  <path d="M13.3337 16.668V3.33464C13.3337 2.89261 13.1581 2.46868 12.8455 2.15612C12.5329 1.84356 12.109 1.66797 11.667 1.66797H8.33366C7.89163 1.66797 7.46771 1.84356 7.15515 2.15612C6.84259 2.46868 6.66699 2.89261 6.66699 3.33464V16.668" stroke="#002F70" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                  <path d="M16.667 5H3.33366C2.41318 5 1.66699 5.74619 1.66699 6.66667V15C1.66699 15.9205 2.41318 16.6667 3.33366 16.6667H16.667C17.5875 16.6667 18.3337 15.9205 18.3337 15V6.66667C18.3337 5.74619 17.5875 5 16.667 5Z" stroke="#002F70" stroke-width="1.66667" stroke-linecap="round" stroke-linejoin="round"/>
                </svg>
                Technical Competencies
              </div>
              <div class="accordion-subtitle">Job-specific technical skills and qualifications</div>
            </div>
          </div>
        </button>
      </h2>
      <div id="collapseTechnical" class="accordion-collapse collapse show" aria-labelledby="headingTechnical" data-bs-parent="#evaluationAccordion">
        <div class="accordion-body">
          <!-- Competency Card 1 -->
          <div class="competency-card question-type-managerial question-type-professional" data-competency-id="TC1">
            <h3 class="competency-title">Understanding of the Position (job knowledge)</h3>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="TC1" id="TC1" value="" required />
              <div class="score-button-group" data-score-field="TC1">
                <button type="button" class="score-btn score-low" data-value="1">
                  <span class="score-label">1<br>Below</span>
                </button>
                <button type="button" class="score-btn score-low" data-value="2">
                  <span class="score-label">2<br>Developing</span>
                </button>
                <button type="button" class="score-btn score-medium" data-value="3">
                  <span class="score-label">3<br>Meets</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="4">
                  <span class="score-label">4<br>Exceeds</span>
                </button>
                <button type="button" class="score-btn score-high" data-value="5">
                  <span class="score-label">5<br>Outstanding</span>
                </button>
              </div>

              <!-- Score Legend -->
              <div class="score-legend">
                <div class="legend-item">
                  <div class="legend-dot low"></div>
                  <span class="legend-text">Low (1-2)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot medium"></div>
                  <span class="legend-text">Meets (3)</span>
                </div>
                <div class="legend-item">
                  <div class="legend-dot high"></div>
                  <span class="legend-text">High (4-5)</span>
                </div>
              </div>
            </div>
          </div>

          <!-- Competency Card 2 -->
          <div class="competency-card question-type-managerial question-type-professional" data-competency-id="TC2">
            <h3 class="competency-title">Relevant Experience</h3>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="TC2" id="TC2" value="" required />
              <div class="score-button-group" data-score-field="TC2">
                <button type="button" class="score-btn" data-value="No">
                  <span class="score-label">No</span>
                </button>
                <button type="button" class="score-btn" data-value="Yes">
                  <span class="score-label">Yes</span>
                </button>
              </div>
            </div>
          </div>

          <!-- Competency Card 3 -->
          <div class="competency-card question-type-managerial question-type-professional" data-competency-id="TC3">
            <h3 class="competency-title">Relevant Education (Qualifications)</h3>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="TC3" id="TC3" value="" required />
              <div class="score-button-group" data-score-field="TC3">
                <button type="button" class="score-btn" data-value="No">
                  <span class="score-label">No</span>
                </button>
                <button type="button" class="score-btn" data-value="Yes">
                  <span class="score-label">Yes</span>
                </button>
              </div>
            </div>
          </div>

          <!-- Competency Card 4 -->
          <div class="competency-card question-type-managerial question-type-professional" data-competency-id="TC4">
            <h3 class="competency-title">Relevant Certificates</h3>
            <div class="competency-score-section">
              <div class="score-label-text">SCORE</div>
              <input type="hidden" name="TC4" id="TC4" value="" required />
              <div class="score-button-group" data-score-field="TC4">
                <button type="button" class="score-btn" data-value="No">
                  <span class="score-label">No</span>
                </button>
                <button type="button" class="score-btn" data-value="Yes">
                  <span class="score-label">Yes</span>
                </button>
              </div>
            </div>
          </div>
        </div>
      </div>
      </div>
    </div>

  </div>

  <div class="eval-actions" style="margin-top: 14px; display: flex; justify-content: flex-end;">
    <button class="eval-submit" type="submit">Submit</button>
  </div>
</form>
Form body footer HTML
Custom CSS
.card-body {
    color: #002f70 !important;
}
tbody, td, tfoot, th, thead, tr{
    color: #002f70 !important;
}
.accordion-header {
    padding: 0 !important;
}

/* Remove accordion styling from all sections */
.accordion-item {
  background-color: transparent;
  border: none;
}

.accordion-button {
  background-color: transparent;
  border: none;
  box-shadow: none;
  padding: 16px 0;
}

.accordion-button:not(.collapsed) {
  background-color: transparent;
  box-shadow: none;
}

.accordion-button:focus {
  box-shadow: none;
  border: none;
}

.accordion-button::after {
  display: none;
}

.accordion-collapse {
  border: none;
}

.accordion-body {
  padding: 0;
  padding-top: 16px;
}
.eval-header.manage-cases-header {
  width: 100%;
  align-items: start !important;
}

.eval-header .events-header.joiner-header p {
  color: #002F70;
  font-weight: 700;
  font-size: 20px;
  margin: 0 0 12px 0;
}



/* Header Styles */
.eval-header-card {
  border: 1px solid #E5EBF0;
  border-radius: 16px;
  padding: 20px 24px;
  background: #fff;
}

.eval-header-main {
  display: flex;
  justify-content: space-between;
  align-items: flex-start;
  gap: 40px;
}

.eval-header-left {
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.eval-name-id {
  display: flex;
  align-items: baseline;
  gap: 8px;
}

.eval-job-title {
  font-size: 13px;
  font-weight: 400;
  color: #8099B2;
  line-height: 18px;
}

.eval-header-right {
  display: flex;
  gap: 32px;
  align-items: flex-start;
}

.eval-header-item {
  display: flex;
  flex-direction: column;
  gap: 4px;
  align-items: flex-start;
}

.eval-label {
  font-size: 10px;
  font-weight: 600;
  line-height: 12px;
  color: #8099B2;
  text-transform: uppercase;
  letter-spacing: 0.5px;
}

.eval-label.employee-id {
  font-size: 14px;
  font-weight: 400;
  color: #8099B2;
  text-transform: none;
  letter-spacing: normal;
}

.eval-value {
  color: #002F70;
  font-weight: 500;
  font-size: 13px;
  line-height: 16px;
}

.eval-value.employee-name {
  font-size: 18px;
  font-weight: 600;
  line-height: 22px;
  color: #002F70;
}

/* Accordion Header Design */
.accordion-header-content {
  display: flex;
  justify-content: space-between;
  align-items: center;
  width: 100%;
  gap: 16px;
}

.accordion-header-left {
  display: flex;
  flex-direction: column;
  gap: 4px;
}

.accordion-title {
  font-size: 16px;
  font-weight: 600;
  color: #002F70;
  line-height: 1.3;
}

.accordion-subtitle {
  font-size: 13px;
  font-weight: 400;
  color: #8099B2;
  line-height: 1.4;
}

.accordion-header-right {
  flex-shrink: 0;
}

.score-pill {
  display: inline-block;
  padding: 4px 12px;
  background: #E8F2FF;
  border: 1px solid #32AFFC;
  border-radius: 12px;
  font-size: 13px;
  font-weight: 600;
  color: #002F70;
  min-width: 40px;
  text-align: center;
}



.competency-card {
  background: #fff;
  border: 1px solid #E5EBF0;
  border-radius: 16px;
  padding: 20px;
  margin-bottom: 16px;
  transition: border-left-color 0.2s ease;
}

.competency-card.has-score {
  border-left: 3px solid #01E17B;
}


.competency-header {
  display: flex;
  flex-direction: row-reverse;
  align-items: center;
  justify-content: space-between;
  margin-bottom: 12px;
}

.competency-pill {
  display: inline-block;
  padding: 6px 12px;
  background: #E8F2FF;
  border: 1px solid #32AFFC;
  border-radius: 20px;
  font-size: 12px;
  font-weight: 600;
  color: #002F70;
}


/* Card Check Icon */
.card-check-icon {
  width: 34px;
  height: 34px;
  color: #8099B2;
  flex-shrink: 0;
  transition: color 0.2s ease;
}

.competency-card.has-score .card-check-icon {
  color: #01E17B;
}

.competency-title {
  font-size: 18px;
  font-weight: 600;
  color: #002F70;
  margin: 0 0 12px 0;
}

.competency-indicators {
  margin-bottom: 16px;
}

.indicator-item {
  font-size: 14px;
  color: #002F70;
  margin-bottom: 6px;
}

.indicator-item.indicator-hidden {
  display: none;
}

.indicator-toggle {
  background: none;
  border: none;
  color: #32AFFC;
  font-size: 13px;
  font-weight: 600;
  cursor: pointer;
  padding: 4px 0;
  text-decoration: underline;
}

.competency-score-section {
  margin-top: 16px;
  padding-top: 16px;
  border-top: 1px solid #E5EBF0;
}

.score-label-text {
  font-size: 11px;
  font-weight: 700;
  color: #8099B2;
  letter-spacing: 0.5px;
  margin-bottom: 12px;
}

.score-button-group {
  display: flex;
  gap: 8px;
  flex-wrap: wrap;
}

.score-btn {
  position: relative;
  min-width: 56px;
  height: 56px;
  border: 1px solid #E5EBF0;
  border-radius: 12px;
  background: #fff;
  cursor: pointer;
  display: flex;
  flex-direction: column;
  align-items: center;
  justify-content: center;
  padding: 8px;
  transition: all 0.2s ease;
}

.score-btn .score-label {
  font-size: 16px;
  font-weight: 600;
  line-height: 1;
  color: #8099B2;
}

.score-btn .score-text {
  font-size: 10px;
  color: #8099B2;
  display: none;
}

.score-btn.selected.score-low {
  border-color: #FFE5E5;
  border-width: 2px;
  background: #FFF5F5;
}

.score-btn.selected.score-low .score-label {
  color: #E53E3E;
}

.score-btn.selected.score-medium {
  border-color: #FFF4E5;
  border-width: 2px;
  background: #FFFBF0;
}

.score-btn.selected.score-medium .score-label {
  color: #F59E0B;
}

.score-btn.selected.score-high {
  border-color: #E5F8F0;
  border-width: 2px;
  background: #F0FDF8;
}

.score-btn.selected.score-high .score-label {
  color: #10B981;
}

.score-legend {
  display: flex;
  gap: 16px;
  margin-top: 20px;
  padding: 12px 16px;
  background: #F8FAFB;
  border-radius: 12px;
  font-size: 12px;
}

.legend-item {
  display: flex;
  align-items: center;
  gap: 6px;
}

.legend-dot {
  width: 12px;
  height: 12px;
  border-radius: 50%;
}

.legend-dot.low {
  background: #E53E3E;
}

.legend-dot.medium {
  background: #F59E0B;
}

.legend-dot.high {
  background: #10B981;
}

/* Yes/No Button Styling */
.score-btn[data-value="Yes"],
.score-btn[data-value="No"] {
  min-width: 80px;
  padding: 8px 16px;
}

.score-btn[data-value="Yes"].selected {
  border-color: #E5F8F0;
  border-width: 2px;
  background: #F0FDF8;
}

.score-btn[data-value="Yes"].selected .score-label {
  color: #10B981;
}

.score-btn[data-value="No"].selected {
  border-color: #FFE5E5;
  border-width: 2px;
  background: #FFF5F5;
}

.score-btn[data-value="No"].selected .score-label {
  color: #E53E3E;
}

@media (max-width: 768px) {
  

.competency-card {
  background: #fff;
  border: 1px solid #E5EBF0;
  border-radius: 16px;
  padding: 20px;
  margin-bottom: 16px;
  transition: border-left-color 0.2s ease;
}

.competency-card.has-score {
  border-left: 3px solid #01E17B;
}
  
  .score-btn {
    min-width: 48px;
    height: 48px;
  }
}

@media (max-width: 992px) {
  .eval-header-row {
    grid-template-columns: 1fr;
  }
}
Custom JS
(function () {
  function getParam(name) {
    try {
      var p = new URLSearchParams(window.location.search || '');
      return (p.get(name) || '').trim();
    } catch (e) {
      return '';
    }
  }

  function setBind(key, val) {
    var nodes = document.querySelectorAll('[data-bind="' + key + '"]');
    for (var i = 0; i < nodes.length; i++) {
      nodes[i].textContent = val || '-';
    }
  }

  // Get EvalID or FormID from URL
  var evalId = getParam('EvalID') || getParam('FormID');
  var isReadOnly = !!getParam('FormID'); // Read-only mode when FormID is used
  console.log('[EvalForm] EvalID/FormID from URL:', evalId);
  console.log('[EvalForm] Read-only mode:', isReadOnly);
  
  if (evalId) {
    // Get current site collection path dynamically (works for both Dev and UAT)
    var siteUrl = window.location.pathname.split('/English')[0];
    var apiUrl = siteUrl + "/English/admin/ManageCareer/_api/web/lists/getbytitle('Evaluated Job')/items(" + evalId + ")?$select=ID,Modified,EmployeeID/Title,EmployeeID/EmployeeID,JobID/Title,EvaluatorID/Title,EvaluatorID/ID&$expand=EmployeeID,JobID,EvaluatorID";
    console.log('[EvalForm] Site URL:', siteUrl);
    console.log('[EvalForm] Fetching data from SharePoint...');
    console.log('[EvalForm] API URL:', apiUrl);
    
    // Fetch all data from SharePoint list "Evaluated Job" by item ID
    fetch(apiUrl, {
      method: 'GET',
      headers: {
        'Accept': 'application/json;odata=verbose',
        'Content-Type': 'application/json;odata=verbose'
      }
    })
    .then(function(response) {
      console.log('[EvalForm] Response status:', response.status);
      console.log('[EvalForm] Response ok:', response.ok);
      return response.json();
    })
    .then(function(data) {
      console.log('[EvalForm] Response data:', data);
      
      if (data.d) {
        var item = data.d;
        console.log('[EvalForm] Found item:', item);
        console.log('[EvalForm] Full item structure:', JSON.stringify(item, null, 2));
        
        // Get employee information from EmployeeID lookup
        if (item.EmployeeID) {
          console.log('[EvalForm] EmployeeID lookup data:', item.EmployeeID);
          
          var employeeId = item.EmployeeID.EmployeeID || '-';
          console.log('[EvalForm] Employee ID:', employeeId);
          setBind('EmployeeId', employeeId);
          
          var employeeName = item.EmployeeID.Title || '-';
          console.log('[EvalForm] Employee Name:', employeeName);
          setBind('EmployeeName', employeeName);
        } else {
          console.warn('[EvalForm] No EmployeeID lookup data found');
          setBind('EmployeeId', '-');
          setBind('EmployeeName', '-');
        }
        
        // Get job title from JobID lookup
        if (item.JobID) {
          console.log('[EvalForm] JobID lookup data:', item.JobID);
          var jobTitle = item.JobID.Title || '-';
          console.log('[EvalForm] Job Title:', jobTitle);
          setBind('JobTitle', jobTitle);
        } else {
          console.warn('[EvalForm] No JobID lookup data found');
          setBind('JobTitle', '-');
        }
        
        // Get evaluator information from EvaluatorID lookup (it's an array)
        console.log('[EvalForm] EvaluatorID data:', item.EvaluatorID);
        
        if (item.EvaluatorID && item.EvaluatorID.results && item.EvaluatorID.results.length > 0) {
          var evaluator = item.EvaluatorID.results[0];
          console.log('[EvalForm] First evaluator:', evaluator);
          console.log('[EvalForm] Evaluator full structure:', JSON.stringify(evaluator, null, 2));
          
          var evaluatorName = evaluator.Title || '-';
          setBind('EvaluatorName', evaluatorName);
          console.log('[EvalForm] Set Evaluator Name:', evaluatorName);
          
          // Fetch evaluator's department with a separate API call
          // Need to get the evaluator's ID to construct the proper API URL
          var evaluatorId = evaluator.ID || evaluator.Id;
          console.log('[EvalForm] Evaluator ID found:', evaluatorId);
          if (evaluatorId) {
            var evaluatorItemUrl = siteUrl + "/English/admin/ManageCareer/_api/web/lists/getbytitle('Evaluators')/items(" + evaluatorId + ")?$select=Department/Title&$expand=Department";
            console.log('[EvalForm] Fetching evaluator department from:', evaluatorItemUrl);
            
            fetch(evaluatorItemUrl, {
              method: 'GET',
              headers: {
                'Accept': 'application/json;odata=verbose',
                'Content-Type': 'application/json;odata=verbose'
              }
            })
            .then(function(deptResponse) {
              console.log('[EvalForm] Department response status:', deptResponse.status);
              console.log('[EvalForm] Department response ok:', deptResponse.ok);
              if (!deptResponse.ok) {
                return deptResponse.text().then(function(text) {
                  console.error('[EvalForm] Department API error response:', text);
                  throw new Error('Department API returned status ' + deptResponse.status);
                });
              }
              return deptResponse.json();
            })
            .then(function(deptData) {
              console.log('[EvalForm] Department response data:', deptData);
              if (deptData.d && deptData.d.Department) {
                var department = deptData.d.Department.Title || '-';
                setBind('EvaluatorDepartment', department);
                console.log('[EvalForm] Set Department:', department);
              } else {
                console.warn('[EvalForm] No Department data in evaluator item');
                setBind('EvaluatorDepartment', '-');
              }
            })
            .catch(function(deptError) {
              console.error('[EvalForm] Error fetching department:', deptError);
              console.error('[EvalForm] Error details:', deptError.message);
              setBind('EvaluatorDepartment', '-');
            });
          } else {
            console.warn('[EvalForm] No evaluator ID found');
            setBind('EvaluatorDepartment', '-');
          }
        } else {
          console.warn('[EvalForm] No EvaluatorID lookup data found');
          setBind('EvaluatorName', '-');
          setBind('EvaluatorDepartment', '-');
        }
        
        // Get evaluation date from Modified field and format as "04 Aug 2026"
        var evalDate = '-';
        if (item.Modified) {
          var date = new Date(item.Modified);
          var day = ('0' + date.getDate()).slice(-2);
          var monthNames = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
          var month = monthNames[date.getMonth()];
          var year = date.getFullYear();
          evalDate = day + ' ' + month + ' ' + year;
        }
        console.log('[EvalForm] Evaluation Date:', evalDate);
        setBind('EvaluationDate', evalDate);
      } else {
        console.warn('[EvalForm] No data found in response');
        setBind('EmployeeId', '-');
        setBind('EmployeeName', '-');
        setBind('JobTitle', '-');
        setBind('EvaluatorName', '-');
        setBind('EvaluationDate', '-');
        setBind('EvaluatorDepartment', '-');
      }
    })
    .catch(function(error) {
      console.error('[EvalForm] Error fetching data:', error);
      console.error('[EvalForm] Error details:', error.message, error.stack);
      // Set all to default on error
      setBind('EmployeeId', '-');
      setBind('EmployeeName', '-');
      setBind('JobTitle', '-');
      setBind('EvaluatorName', '-');
      setBind('EvaluationDate', '-');
      setBind('EvaluatorDepartment', '-');
    });
  } else {
    console.warn('[EvalForm] No EvalID or FormID provided in URL');
    // No ID provided, set all to default
    setBind('EmployeeId', '-');
    setBind('EmployeeName', '-');
    setBind('JobTitle', '-');
    setBind('EvaluatorName', '-');
    setBind('EvaluationDate', '-');
    setBind('EvaluatorDepartment', '-');
  }

  // Convert all select elements to button-based scoring
  // Note: BC fields are already in card format in HTML, so we only convert TC and PhScore
  function convertSelectsToButtons() {
    var selects = document.querySelectorAll('select[name^="TC"], select[name^="PhScore"]');
    
    selects.forEach(function(select) {
      var name = select.getAttribute('name');
      var id = select.getAttribute('id');
      var required = select.hasAttribute('required');
      var isDisabled = select.disabled;
      var currentValue = select.value;
      
      // Get all options
      var options = Array.from(select.options).map(function(opt) {
        return { value: opt.value, text: opt.text };
      });
      
      // Create hidden input
      var hiddenInput = document.createElement('input');
      hiddenInput.type = 'hidden';
      hiddenInput.name = name;
      hiddenInput.id = id;
      hiddenInput.value = currentValue;
      if (required) hiddenInput.required = true;
      
      // Create button group container
      var buttonGroup = document.createElement('div');
      buttonGroup.className = 'score-button-group';
      buttonGroup.setAttribute('data-score-field', name);
      
      // Create buttons for each option
      options.forEach(function(opt, index) {
        var button = document.createElement('button');
        button.type = 'button';
        button.className = 'score-btn';
        
        // Add color-coded classes based on score value
        var scoreValue = parseInt(opt.value);
        if (!isNaN(scoreValue)) {
          if (scoreValue <= 2) {
            button.classList.add('score-low');
          } else if (scoreValue === 3) {
            button.classList.add('score-medium');
          } else if (scoreValue >= 4) {
            button.classList.add('score-high');
          }
        }
        
        button.setAttribute('data-value', opt.value);
        if (isDisabled) button.disabled = true;
        if (currentValue === opt.value) button.classList.add('selected');
        
        var label = document.createElement('span');
        label.className = 'score-label';
        label.textContent = opt.text;
        
        button.appendChild(label);
        buttonGroup.appendChild(button);
        
        // Add click handler
        button.addEventListener('click', function() {
          if (button.disabled) return;
          
          // Remove selected class from all buttons in this group
          var allButtons = buttonGroup.querySelectorAll('.score-btn');
          allButtons.forEach(function(btn) {
            btn.classList.remove('selected');
          });
          
          // Add selected class to clicked button
          button.classList.add('selected');
          
          // Update hidden input value
          hiddenInput.value = opt.value;
          
          // Update section check icon in accordion header
          var accordionItem = button.closest('.accordion-item');
          if (accordionItem) {
            var accordionButton = accordionItem.querySelector('.accordion-button');
            if (accordionButton) {
              accordionButton.classList.add('has-score');
            }
          }
          
          // Update card-level check icon
          var competencyCard = button.closest('.competency-card');
          if (competencyCard) {
            competencyCard.classList.add('has-score');
          }
          
          // Trigger change event for score calculation
          var event = new Event('change', { bubbles: true });
          hiddenInput.dispatchEvent(event);
        });
      });
      
      // Create container for hidden input and button group
      var container = document.createElement('div');
      container.appendChild(hiddenInput);
      container.appendChild(buttonGroup);
      
      // Replace select with new elements
      select.parentNode.replaceChild(container, select);
    });
  }
  
  // Setup click handlers for hardcoded BC/TC button groups
  function setupBcButtonHandlers() {
    var bcButtonGroups = document.querySelectorAll('.score-button-group[data-score-field^="BC"], .score-button-group[data-score-field^="TC"]');
    
    bcButtonGroups.forEach(function(buttonGroup) {
      var fieldName = buttonGroup.getAttribute('data-score-field');
      var hiddenInput = buttonGroup.parentElement.querySelector('input[name="' + fieldName + '"]');
      if (!hiddenInput) return;
      
      var buttons = buttonGroup.querySelectorAll('.score-btn');
      buttons.forEach(function(button) {
        button.addEventListener('click', function() {
          if (button.disabled) return;
          
          // Remove selected class from all buttons in this group
          buttons.forEach(function(btn) {
            btn.classList.remove('selected');
          });
          
          // Add selected class to clicked button
          button.classList.add('selected');
          
          // Update hidden input value
          var value = button.getAttribute('data-value');
          hiddenInput.value = value;
          
          // Update section check icon in accordion header
          var accordionItem = button.closest('.accordion-item');
          if (accordionItem) {
            var accordionButton = accordionItem.querySelector('.accordion-button');
            if (accordionButton) {
              accordionButton.classList.add('has-score');
            }
          }
          
          // Update card-level check icon for Professional Competency cards
          var competencyCard = button.closest('.competency-card');
          if (competencyCard) {
            competencyCard.classList.add('has-score');
          }
          
          // Trigger change event for score calculation
          var event = new Event('change', { bubbles: true });
          hiddenInput.dispatchEvent(event);
        });
      });
    });
  }
  
  // Handle indicator toggle functionality
  function setupIndicatorToggles() {
    if (root.__indicatorToggleClickHandler) {
      root.removeEventListener('click', root.__indicatorToggleClickHandler);
    }

    root.__indicatorToggleClickHandler = function(event) {
      var target = event.target;
      var toggle = target && typeof target.closest === 'function'
        ? target.closest('.indicator-toggle')
        : null;
      if (!toggle || !root.contains(toggle)) return;

      var indicatorsContainer = toggle.closest('.competency-indicators');
      if (!indicatorsContainer) return;

      var hiddenItems = indicatorsContainer.querySelectorAll('.indicator-item.indicator-hidden');
      var isExpanded = toggle.getAttribute('data-expanded') === 'true';

      if (isExpanded) {
        hiddenItems.forEach(function(item) {
          item.style.display = 'none';
        });
        var hiddenCount = hiddenItems.length;
        toggle.textContent = '+' + hiddenCount + ' more indicator' + (hiddenCount > 1 ? 's' : '');
        toggle.setAttribute('data-expanded', 'false');
      } else {
        hiddenItems.forEach(function(item) {
          item.style.display = 'block';
        });
        toggle.textContent = 'Show less';
        toggle.setAttribute('data-expanded', 'true');
      }
    };

    root.addEventListener('click', root.__indicatorToggleClickHandler);
  }
  
  // Function to disable all form inputs for read-only mode
  function setFormReadOnly() {
    console.log('[EvalForm] Setting form to read-only mode');
    
    // Log all BC field values for debugging
    console.log('[EvalForm] Checking all BC field values:');
    for (var i = 1; i <= 12; i++) {
      var bcInput = document.querySelector('input[name="BC' + i + '"]');
      if (bcInput) {
        console.log('[EvalForm] BC' + i + ' value:', bcInput.value || '(empty)');
      }
    }
    
    // First, ensure hidden inputs have their values set and apply selected state to buttons
    var allButtonGroups = document.querySelectorAll('.score-button-group');
    allButtonGroups.forEach(function(group) {
      var fieldName = group.getAttribute('data-score-field');
      if (!fieldName) return;
      
      var hiddenInput = document.querySelector('input[name="' + fieldName + '"]');
      if (!hiddenInput) return;
      
      var savedValue = hiddenInput.value;
      
      // If hidden input is empty, check if any button has 'selected' class and update the hidden input
      if (!savedValue || savedValue.trim() === '') {
        var buttons = group.querySelectorAll('.score-btn');
        buttons.forEach(function(btn) {
          if (btn.classList.contains('selected')) {
            var btnValue = btn.getAttribute('data-value');
            if (btnValue) {
              hiddenInput.value = btnValue;
              savedValue = btnValue;
              console.log('[EvalForm] Updated hidden input for', fieldName, 'from selected button:', btnValue);
            }
          }
        });
      }
      
      if (!savedValue) return;
      
      // Find and select the button with matching value
      var buttons = group.querySelectorAll('.score-btn');
      buttons.forEach(function(btn) {
        if (btn.getAttribute('data-value') === savedValue) {
          btn.classList.add('selected');
          console.log('[EvalForm] Pre-selected button for', fieldName, ':', savedValue);
        }
      });
    });
    
    // Disable all score buttons
    var allButtons = document.querySelectorAll('.score-btn');
    allButtons.forEach(function(btn) {
      btn.disabled = true;
      btn.style.cursor = 'not-allowed';
      // Don't reduce opacity for selected buttons so they're clearly visible
      if (!btn.classList.contains('selected')) {
        btn.style.opacity = '0.6';
      }
    });
    
    // Disable all input fields
    var allInputs = document.querySelectorAll('input, textarea, select');
    allInputs.forEach(function(input) {
      input.disabled = true;
    });
    
    // Disable submit button if exists
    var submitButtons = document.querySelectorAll('button[type="submit"], input[type="submit"]');
    submitButtons.forEach(function(btn) {
      btn.disabled = true;
      btn.style.cursor = 'not-allowed';
      btn.style.opacity = '0.6';
    });
  }
  
  // Run conversion and setup after a short delay to ensure DOM is ready
  setTimeout(function() {
    setupBcButtonHandlers();
    convertSelectsToButtons();
    setupIndicatorToggles();
    
    // Apply read-only mode if FormID is used - with additional delay to ensure React has populated fields
    if (isReadOnly) {
      setTimeout(function() {
        setFormReadOnly();
      }, 500);
    }
  }, 100);
})();

Visibility
Show in mobile and email view

On