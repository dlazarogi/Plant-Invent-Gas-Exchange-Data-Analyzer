.. _individual_file-label:

Starting the individual file process
====================================

In the input box you can browse and select the individual file you want to analyze.

.. figure:: ../getting_started/individual_file.png
  :align: center


Navigating to the source folder containing the file to process will allow you to select an individual file.

.. figure:: ind_file_selector.png
  :align: center


Afterwards you press the ``Process File`` button and wait until all the calculations and plots are generated

.. figure:: ind_file_running.png
  :align: center


Once the process is completed a pop up message emerges and you accept to continue. On the side panel new information is available.

In the **Processing Controls** area you can automatically ``Select All`` or ``Deselect All`` buttons. By default all channels are selected. Alternatively, you can left click any channel individually. The effect will apply to tables and data display

Remove Initial Points, Remove Final Points and Shift Start Time input boxes will allow to reduce from the raw data to the calculated data table and plots, adjusting the window to be displayed. To be executed, you will need to press the ``Apply Changes`` button. All these changes will be downloadable as they are displayed in the api for the any further use of the user.

In the **Time Range Information**, it will be displayed a summary of the processed file information, and it will be updated with any change in the **Processing Controls** area and if channel names are changed in the ``Interactive Calculated Data`` tab

.. figure:: ind_file_side_1.png
  :align: center


The **Visualization Settings** area will allow to choose among a list of different colorblind palettes. After selection, the process will re-draw all the plots and you will have to wait until the process is completed to execute any further actions.

.. figure:: ind_file_side_2.png
  :align: center


The **Absorbed Radiation Coefficients** will include two informative tables. The Maximum light intensity values at different heights are references according to the system. The Light Intensity Coefficients allows to have a reference PARi light intensity to modify the absorbed radiation of your experiment to the value or values (in case of using several light intensities and colors). You will lear more in the RED+BLUE light chapter.

.. figure:: ind_file_side_3.png
  :align: center

