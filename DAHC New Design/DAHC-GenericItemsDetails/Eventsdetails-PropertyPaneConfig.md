<article class="event-details" dir="rtl" style="text-align:right;">
  <!-- Title above the media -->
  <header class="ed-title-container">
    <h1 class="ed-title">{{Arabic Title||Title}}</h1>
  </header>


  {{#if Photos}}
    <div class="ed-media">
      <img src="{{Photos}}" alt="{{Arabic Title||Title}}" />
    </div>
  {{/if}}
  
  <!-- Date and Time row - following NewsDetails pattern -->
  <div class="ed-header-row">
    <div class="ed-date-container">
      {{#if StartDate_x002f_Time}}
        <div class="ed-date">
		<img src="../../assets/DubaiHealth/images/date-blue.svg" alt="Date" class="ad-icon" />
		{{StartDate_x002f_Time|date}} - {{EndDate_x002f_Time|date}}</div>
      {{/if}}
    </div>
    <div class="event-details-time">
      {{#if StartDate_x002f_Time}}
        <div class="ed-time">
		<img src="../../assets/DubaiHealth/images/time-blue.svg" alt="Date" class="ad-icon" />
          {{StartDate_x002f_Time|time}}
           - {{EndDate_x002f_Time|time}}
        </div>
      {{/if}}
    </div>
  </div>

  
  <section class="ed-body">
    <div class="event-full-description">
      {{ArabicDescription||Description}}
    </div>
    

    

  </section>
  

</article>