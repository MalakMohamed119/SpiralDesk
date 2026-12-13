import { AfterViewInit, Component } from '@angular/core';
import { mountSpiralDesk } from './app-ui.js';

@Component({
  selector: 'app-root',
  standalone: true,
  template: '<div id="app"></div>'
})
export class AppComponent implements AfterViewInit {
  ngAfterViewInit(): void {
    mountSpiralDesk();
  }
}
