'*********************************************************************
'*
'* $Id: yocto_display.vb version 2.1.17561 (build 77561) $
'*
'* Implements yFindDisplay(), the high-level API for Display functions
'*
'* - - - - - - - - - License information: - - - - - - - - -
'*
'*  Copyright (C) 2011 and beyond by Yoctopuce Sarl, Switzerland.
'*
'*  Yoctopuce Sarl (hereafter Licensor) grants to you a perpetual
'*  non-exclusive license to use, modify, copy and integrate this
'*  file into your software for the sole purpose of interfacing
'*  with Yoctopuce products.
'*
'*  You may reproduce and distribute copies of this file in
'*  source or object form, as long as the sole purpose of this
'*  code is to interface with Yoctopuce products. You must retain
'*  this notice in the distributed source file.
'*
'*  You should refer to Yoctopuce General Terms and Conditions
'*  for additional information regarding your rights and
'*  obligations.
'*
'*  THE SOFTWARE AND DOCUMENTATION ARE PROVIDED 'AS IS' WITHOUT
'*  WARRANTY OF ANY KIND, EITHER EXPRESS OR IMPLIED, INCLUDING
'*  WITHOUT LIMITATION, ANY WARRANTY OF MERCHANTABILITY, FITNESS
'*  FOR A PARTICULAR PURPOSE, TITLE AND NON-INFRINGEMENT. IN NO
'*  EVENT SHALL LICENSOR BE LIABLE FOR ANY INCIDENTAL, SPECIAL,
'*  INDIRECT OR CONSEQUENTIAL DAMAGES, LOST PROFITS OR LOST DATA,
'*  COST OF PROCUREMENT OF SUBSTITUTE GOODS, TECHNOLOGY OR
'*  SERVICES, ANY CLAIMS BY THIRD PARTIES (INCLUDING BUT NOT
'*  LIMITED TO ANY DEFENSE THEREOF), ANY CLAIMS FOR INDEMNITY OR
'*  CONTRIBUTION, OR OTHER SIMILAR COSTS, WHETHER ASSERTED ON THE
'*  BASIS OF CONTRACT, TORT (INCLUDING NEGLIGENCE), BREACH OF
'*  WARRANTY, OR OTHERWISE.
'*
'*********************************************************************/


Imports YDEV_DESCR = System.Int32
Imports YFUN_DESCR = System.Int32
Imports System.Runtime.InteropServices
Imports System.Text

Module yocto_display

  Public Const Y_NB_MAX_DISPLAY_LAYER As Integer = 10

  REM --- (generated code: YDisplayLayer globals)

 Public Enum  Y_ALIGN
  TOP_LEFT = 0
  CENTER_LEFT = 1
  BASELINE_LEFT = 2
  BOTTOM_LEFT = 3
  TOP_CENTER = 4
  CENTER = 5
  BASELINE_CENTER = 6
  BOTTOM_CENTER = 7
  TOP_DECIMAL = 8
  CENTER_DECIMAL = 9
  BASELINE_DECIMAL = 10
  BOTTOM_DECIMAL = 11
  TOP_RIGHT = 12
  CENTER_RIGHT = 13
  BASELINE_RIGHT = 14
  BOTTOM_RIGHT = 15
end enum
 Public Enum  Y_QRMODE
  UPCASE_ECCL = 0
  UPCASE_ECCM = 1
  UPCASE_ECCQ = 2
  UPCASE_ECCH = 3
  BYTES_ECCL = 4
  BYTES_ECCM = 5
  BYTES_ECCQ = 6
  BYTES_ECCH = 7
end enum
  REM --- (end of generated code: YDisplayLayer globals)
  REM --- (generated code: YDisplay globals)

 Public Enum  Y_FASTREFRESH
  WHENEVER_POSSIBLE = 0
  WHENEVER_SUPPORTED = 1
  NEVER = 2
  INVALID = 3
end enum
 Public Enum  Y_REGENERATE
  ON_REQUEST_ONLY = 0
  EVERY_DAY = 1
  EVERY_12H = 2
  EVERY_6H = 3
  EVERY_3H = 4
  EVERY_2H = 5
  EVERY_HOUR = 6
  EVERY_30MIN = 7
  EVERY_15MIN = 8
  EVERY_480 = 9
  EVERY_432 = 10
  EVERY_360 = 11
  EVERY_288 = 12
  EVERY_240 = 13
  EVERY_192 = 14
  EVERY_144 = 15
  EVERY_96 = 16
  EVERY_48 = 17
  EVERY_36 = 18
  EVERY_24 = 19
  EVERY_12 = 20
  EVERY_10 = 21
  EVERY_8 = 22
  EVERY_6 = 23
  EVERY_4 = 24
  ALWAYS = 25
  INVALID = 26
end enum
 Public Enum  Y_DISPLAYSTATE
  FAILURE = 0
  OFF = 1
  POWERING = 2
  IDLE = 3
  REFRESHING = 4
  INVALID = 5
end enum
  Public Const Y_ENABLED_FALSE As Integer = 0
  Public Const Y_ENABLED_TRUE As Integer = 1
  Public Const Y_ENABLED_INVALID As Integer = -1
  Public Const Y_STARTUPSEQ_INVALID As String = YAPI.INVALID_STRING
  Public Const Y_BRIGHTNESS_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_AUTOINVERTDELAY_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_ORIENTATION_LEFT As Integer = 0
  Public Const Y_ORIENTATION_UP As Integer = 1
  Public Const Y_ORIENTATION_RIGHT As Integer = 2
  Public Const Y_ORIENTATION_DOWN As Integer = 3
  Public Const Y_ORIENTATION_INVALID As Integer = -1
  Public Const Y_DISPLAYPANEL_INVALID As String = YAPI.INVALID_STRING
  Public Const Y_DISPLAYWIDTH_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_DISPLAYHEIGHT_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_DISPLAYTYPE_MONO As Integer = 0
  Public Const Y_DISPLAYTYPE_EPAPER_BW As Integer = 1
  Public Const Y_DISPLAYTYPE_EPAPER_BWR As Integer = 2
  Public Const Y_DISPLAYTYPE_EPAPER_BWRY As Integer = 3
  Public Const Y_DISPLAYTYPE_INVALID As Integer = -1
  Public Const Y_LAYERWIDTH_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_LAYERHEIGHT_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_LAYERCOUNT_INVALID As Integer = YAPI.INVALID_UINT
  Public Const Y_COMMAND_INVALID As String = YAPI.INVALID_STRING
  Public Delegate Sub YDisplayValueCallback(ByVal func As YDisplay, ByVal value As String)
  Public Delegate Sub YDisplayTimedReportCallback(ByVal func As YDisplay, ByVal measure As YMeasure)
  REM --- (end of generated code: YDisplay globals)

  REM --- (generated code: YDisplayLayer class start)

  '''*
  ''' <summary>
  '''   Each <c>DisplayLayer</c> represents an image layer containing objects
  '''   to display (bitmaps, text, etc.).
  ''' <para>
  '''   The content is displayed only when
  '''   the layer is active on the screen (and not masked by other
  '''   overlapping layers).
  ''' </para>
  ''' </summary>
  '''/
  Public Class YDisplayLayer
    REM --- (end of generated code: YDisplayLayer class start)

    REM --- (generated code: YDisplayLayer definitions)
    Public Const NO_INK As Integer = -1
    Public Const BG_INK As Integer = -2
    Public Const FG_INK As Integer = -3
    REM --- (end of generated code: YDisplayLayer definitions)

    REM --- (generated code: YDisplayLayer attributes declaration)
    Protected _cmdbuff As String
    Protected _hidden As Boolean
    Protected _polyPrevX As Integer
    Protected _polyPrevY As Integer
    REM --- (end of generated code: YDisplayLayer attributes declaration)


    REM --- (generated code: YDisplayLayer private methods declaration)

    REM --- (end of generated code: YDisplayLayer private methods declaration)

    REM --- (generated code: YDisplayLayer public methods declaration)
    Public Overridable Function must_be_flushed() As Boolean
      Return (Me._cmdbuff).Length > 0
    End Function

    Public Overridable Function resetHiddenFlag() As Integer
      Me._hidden = False
      Return YAPI.SUCCESS
    End Function

    Public Overridable Function flush_now() As Integer
      Dim res As Integer = 0
      res = YAPI.SUCCESS
      If ((Me._cmdbuff).Length > 0) Then
        res = Me._display.sendCommand(Me._cmdbuff)
        Me._cmdbuff = ""
      End If
      Return res
    End Function

    Public Overridable Function command_push(cmd As String) As Integer
      Dim res As Integer = 0
      res = YAPI.SUCCESS
      If ((Me._cmdbuff).Length + (cmd).Length >= 64) Then
        REM // force flush before, to prevent overflow
        Me.flush_now()
      End If
      If ((Me._cmdbuff).Length = 0) Then
        REM // always prepend layer ID first
        Me._cmdbuff = (Me._id).ToString()
      End If
      Me._cmdbuff = Me._cmdbuff + cmd
      Return res
    End Function

    Public Overridable Function command_flush(cmd As String) As Integer
      Dim res As Integer = 0

      res = Me.command_push(cmd)
      If (Me._hidden) Then
        Return res
      End If
      If (Me._display.isFrozen()) Then
        Return res
      End If
      Return Me.flush_now()
    End Function

    '''*
    ''' <summary>
    '''   Reverts the layer to its initial state (fully transparent, default settings).
    ''' <para>
    '''   Reinitializes the drawing pointer to the upper left position,
    '''   and selects the most visible pen color. If you only want to erase the layer
    '''   content, use the method <c>clear()</c> instead.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function reset() As Integer
      Me._hidden = False
      Return Me.command_flush("X")
    End Function

    '''*
    ''' <summary>
    '''   Erases the whole content of the layer (makes it fully transparent).
    ''' <para>
    '''   This method does not change any other attribute of the layer.
    '''   To reinitialize the layer attributes to defaults settings, use the method
    '''   <c>reset()</c> instead.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function clear() As Integer
      Return Me.command_flush("x")
    End Function

    '''*
    ''' <summary>
    '''   Selects the color to be used for all subsequent drawing functions,
    '''   for filling as well as for line and text drawing.
    ''' <para>
    '''   To select a different fill and outline color, use
    '''   <c>selectFillColor</c> and <c>selectLineColor</c>.
    '''   The pen color is provided as an RGB value.
    '''   For grayscale or monochrome displays, the value is
    '''   automatically converted to the proper range.
    ''' </para>
    ''' </summary>
    ''' <param name="color">
    '''   the desired pen color, as a 24-bit RGB value
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectColorPen(color As Integer) As Integer
      Return Me.command_push("c" + (color).ToString("x06"))
    End Function

    '''*
    ''' <summary>
    '''   Selects the pen gray level for all subsequent drawing functions,
    '''   for filling as well as for line and text drawing.
    ''' <para>
    '''   To select a different fill and outline color, use
    '''   <c>selectFillColor</c> and <c>selectLineColor</c>.
    '''   The gray level is provided as a number between
    '''   0 (black) and 255 (white, or whichever the lightest color is).
    '''   For monochrome displays (without gray levels), any value
    '''   lower than 128 is rendered as black, and any value equal
    '''   or above to 128 is non-black.
    ''' </para>
    ''' </summary>
    ''' <param name="graylevel">
    '''   the desired gray level, from 0 to 255
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectGrayPen(graylevel As Integer) As Integer
      Return Me.command_push("g" + Convert.ToString(graylevel))
    End Function

    '''*
    ''' <summary>
    '''   Selects an eraser instead of a pen for all subsequent drawing functions,
    '''   except for bitmap copy functions.
    ''' <para>
    '''   Any point drawn using the eraser
    '''   becomes transparent (as when the layer is empty), showing the other
    '''   layers beneath it.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectEraser() As Integer
      Return Me.command_push("e")
    End Function

    '''*
    ''' <summary>
    '''   Selects the color to be used for filling rectangular bars,
    '''   discs and polygons.
    ''' <para>
    '''   The color is provided as an RGB value.
    '''   For grayscale or monochrome displays, the value is
    '''   automatically converted to the proper range.
    '''   You can also use the constants <c>FG_INK</c> to use the
    '''   default drawing colour, <c>BG_INK</c> to use the default
    '''   background colour, and <c>NO_INK</c> to disable filling.
    ''' </para>
    ''' </summary>
    ''' <param name="color">
    '''   the desired drawing color, as a 24-bit RGB value,
    '''   or one of the constants <c>NO_INK</c>, <c>FG_INK</c>
    '''   or <c>BG_INK</c>
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectFillColor(color As Integer) As Integer
      Dim r As Integer = 0
      Dim g As Integer = 0
      Dim b As Integer = 0
      If (color=-1) Then
        Return Me.command_push("f_")
      End If
      If (color=-2) Then
        Return Me.command_push("f-")
      End If
      If (color=-3) Then
        Return Me.command_push("f.")
      End If
      r = (((color >> 20)) And (15))
      g = (((color >> 12)) And (15))
      b = (((color >> 4)) And (15))
      Return Me.command_push("f" + (r).ToString("x") + "" + (g).ToString("x") + "" + (b).ToString("x"))
    End Function

    '''*
    ''' <summary>
    '''   Selects the color to be used for drawing the outline of rectangular
    '''   bars, discs and polygons, as well as for drawing lines and text.
    ''' <para>
    '''   The color is provided as an RGB value.
    '''   For grayscale or monochrome displays, the value is
    '''   automatically converted to the proper range.
    '''   You can also use the constants <c>FG_INK</c> to use the
    '''   default drawing colour, <c>BG_INK</c> to use the default
    '''   background colour, and <c>NO_INK</c> to disable outline drawing.
    ''' </para>
    ''' </summary>
    ''' <param name="color">
    '''   the desired drawing color, as a 24-bit RGB value,
    '''   or one of the constants <c>NO_INK</c>, <c>FG_INK</c>
    '''   or <c>BG_INK</c>
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectLineColor(color As Integer) As Integer
      Dim r As Integer = 0
      Dim g As Integer = 0
      Dim b As Integer = 0
      If (color=-1) Then
        Return Me.command_push("l_")
      End If
      If (color=-2) Then
        Return Me.command_push("l-")
      End If
      If (color=-3) Then
        Return Me.command_push("l*")
      End If
      r = (((color >> 20)) And (15))
      g = (((color >> 12)) And (15))
      b = (((color >> 4)) And (15))
      Return Me.command_push("l" + (r).ToString("x") + "" + (g).ToString("x") + "" + (b).ToString("x"))
    End Function

    '''*
    ''' <summary>
    '''   Selects the line width for drawing the outline of rectangular
    '''   bars, discs and polygons, as well as for drawing lines.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="width">
    '''   the desired line width, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectLineWidth(width As Integer) As Integer
      Return Me.command_push("t" + Convert.ToString(width))
    End Function

    Public Overridable Function setAntialiasingMode(mode As Boolean) As Integer
      Return Me.command_push("a" + YAPI._boolToStr(mode))
    End Function

    '''*
    ''' <summary>
    '''   Draws a single pixel at the specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawPixel(x As Integer, y As Integer) As Integer
      Return Me.command_flush("P" + Convert.ToString(x) + "," + Convert.ToString(y))
    End Function

    '''*
    ''' <summary>
    '''   Draws an empty rectangle at a specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x1">
    '''   the distance from left of layer to the left border of the rectangle, in pixels
    ''' </param>
    ''' <param name="y1">
    '''   the distance from top of layer to the top border of the rectangle, in pixels
    ''' </param>
    ''' <param name="x2">
    '''   the distance from left of layer to the right border of the rectangle, in pixels
    ''' </param>
    ''' <param name="y2">
    '''   the distance from top of layer to the bottom border of the rectangle, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawRect(x1 As Integer, y1 As Integer, x2 As Integer, y2 As Integer) As Integer
      Return Me.command_flush("R" + Convert.ToString(x1) + "," + Convert.ToString(y1) + "," + Convert.ToString(x2) + "," + Convert.ToString(y2))
    End Function

    '''*
    ''' <summary>
    '''   Draws a filled rectangular bar at a specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x1">
    '''   the distance from left of layer to the left border of the rectangle, in pixels
    ''' </param>
    ''' <param name="y1">
    '''   the distance from top of layer to the top border of the rectangle, in pixels
    ''' </param>
    ''' <param name="x2">
    '''   the distance from left of layer to the right border of the rectangle, in pixels
    ''' </param>
    ''' <param name="y2">
    '''   the distance from top of layer to the bottom border of the rectangle, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawBar(x1 As Integer, y1 As Integer, x2 As Integer, y2 As Integer) As Integer
      Return Me.command_flush("B" + Convert.ToString(x1) + "," + Convert.ToString(y1) + "," + Convert.ToString(x2) + "," + Convert.ToString(y2))
    End Function

    '''*
    ''' <summary>
    '''   Draws an empty circle at a specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the center of the circle, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the center of the circle, in pixels
    ''' </param>
    ''' <param name="r">
    '''   the radius of the circle, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawCircle(x As Integer, y As Integer, r As Integer) As Integer
      Return Me.command_flush("C" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + Convert.ToString(r))
    End Function

    '''*
    ''' <summary>
    '''   Draws a filled disc at a given position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the center of the disc, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the center of the disc, in pixels
    ''' </param>
    ''' <param name="r">
    '''   the radius of the disc, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawDisc(x As Integer, y As Integer, r As Integer) As Integer
      Return Me.command_flush("D" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + Convert.ToString(r))
    End Function

    '''*
    ''' <summary>
    '''   Selects a font to use for the next text drawing functions, by providing the name of the
    '''   font file.
    ''' <para>
    '''   You can use a built-in font as well as a font file that you have previously
    '''   uploaded to the device built-in memory. If you experience problems selecting a font
    '''   file, check the device logs for any error message such as missing font file or bad font
    '''   file format.
    ''' </para>
    ''' </summary>
    ''' <param name="fontname">
    '''   the font file name, embedded fonts are 8x8.yfm, Small.yfm, Medium.yfm, Large.yfm (not available on
    '''   Yocto-MiniDisplay).
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function selectFont(fontname As String) As Integer
      Return Me.command_push("&" + fontname + "" + Chr(27))
    End Function

    '''*
    ''' <summary>
    '''   Draws a text string at the specified position.
    ''' <para>
    '''   The point of the text that is aligned
    '''   to the specified pixel position is called the anchor point, and can be chosen among
    '''   several options. Text is rendered from left to right, without implicit wrapping.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the text anchor point, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the text anchor point, in pixels
    ''' </param>
    ''' <param name="anchor">
    '''   the text anchor point, chosen among the <c>YDisplayLayer.ALIGN</c> enumeration:
    '''   <c>YDisplayLayer.ALIGN_TOP_LEFT</c>,         <c>YDisplayLayer.ALIGN_CENTER_LEFT</c>,
    '''   <c>YDisplayLayer.ALIGN_BASELINE_LEFT</c>,    <c>YDisplayLayer.ALIGN_BOTTOM_LEFT</c>,
    '''   <c>YDisplayLayer.ALIGN_TOP_CENTER</c>,       <c>YDisplayLayer.ALIGN_CENTER</c>,
    '''   <c>YDisplayLayer.ALIGN_BASELINE_CENTER</c>,  <c>YDisplayLayer.ALIGN_BOTTOM_CENTER</c>,
    '''   <c>YDisplayLayer.ALIGN_TOP_DECIMAL</c>,      <c>YDisplayLayer.ALIGN_CENTER_DECIMAL</c>,
    '''   <c>YDisplayLayer.ALIGN_BASELINE_DECIMAL</c>, <c>YDisplayLayer.ALIGN_BOTTOM_DECIMAL</c>,
    '''   <c>YDisplayLayer.ALIGN_TOP_RIGHT</c>,        <c>YDisplayLayer.ALIGN_CENTER_RIGHT</c>,
    '''   <c>YDisplayLayer.ALIGN_BASELINE_RIGHT</c>,   <c>YDisplayLayer.ALIGN_BOTTOM_RIGHT</c>.
    ''' </param>
    ''' <param name="text">
    '''   the text string to draw
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawText(x As Integer, y As Integer, anchor As Y_ALIGN, text As String) As Integer
      Dim textlen As Integer = 0
      Dim destname As String
      textlen = (text).Length
      If (textlen > 60) Then
        If (textlen > 1000) Then
          Me._display._throw(YAPI.INVALID_ARGUMENT, "text too large (max 1000 characters)")
          Return YAPI.INVALID_ARGUMENT
        End If
        Me._display.flushLayers()
        destname = "layer" + Convert.ToString(Me._id) + ":T" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + Convert.ToString(anchor) + ","
        Return Me._display.upload(destname,YAPI.DefaultEncoding.GetBytes(text))
      End If
      Return Me.command_flush("T" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + Convert.ToString(anchor) + "," + text + "" + Chr(27))
    End Function

    '''*
    ''' <summary>
    '''   Draws an image previously uploaded to the device filesystem, at the specified position.
    ''' <para>
    '''   At present time, GIF images are the only supported image format. If you experience
    '''   problems using an image file, check the device logs for any error message such as
    '''   missing image file or bad image file format.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the left of the image, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the top of the image, in pixels
    ''' </param>
    ''' <param name="imagename">
    '''   the GIF file name
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawImage(x As Integer, y As Integer, imagename As String) As Integer
      Return Me.command_flush("*" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + imagename + "" + Chr(27))
    End Function

    '''*
    ''' <summary>
    '''   Draws a GIF image provided as a binary buffer at the specified position.
    ''' <para>
    '''   If the image drawing must be included in an animation sequence, save it
    '''   in the device filesystem first and use <c>drawImage</c> instead.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the left of the image, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the top of the image, in pixels
    ''' </param>
    ''' <param name="gifimage">
    '''   a binary object with the content of a GIF file
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawGIF(x As Integer, y As Integer, gifimage As Byte()) As Integer
      Dim destname As String
      Me._display.flushLayers()
      destname = "layer" + Convert.ToString(Me._id) + ":G,-1@" + Convert.ToString(x) + "," + Convert.ToString(y)
      Return Me._display.upload(destname,gifimage)
    End Function

    '''*
    ''' <summary>
    '''   Displays a QR code at the specified position on the layer.
    ''' <para>
    '''   You can choose from several
    '''   QR code representation modes, depending on the desired content type (restricted alphabet
    '''   vs. all characters) and the error correction level (ECC level, which can be Low, Medium,
    '''   Quartile, or High). A code with a full character set and a higher error correction level is
    '''   larger than a code with a limited character set and a low error correction level. You can
    '''   precalculate the size of the QR code before displaying it by calling this function with
    '''   a zoom factor of zero.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance in pixels from the left edge of the layer to the left edge of the QR code
    ''' </param>
    ''' <param name="y">
    '''   the distance in pixels from the top edge of the layer to the top edge of the QR code
    ''' </param>
    ''' <param name="mode">
    '''   the QR code encoding mode, selected from the enumeration <c>YDisplayLayer.QRMODE</c>:
    '''   <c>YDisplayLayer.QRMODE_BYTES_ECCH</c>, <c>YDisplayLayer.QRMODE_BYTES_ECCQ</c>,
    '''   <c>YDisplayLayer.QRMODE_BYTES_ECCM</c>, <c>YDisplayLayer.QRMODE_BYTES_ECCL</c>,
    '''   <c>YDisplayLayer.QRMODE_UPCASE_ECCH</c>, <c>YDisplayLayer.QRMODE_UPCASE_ECCQ</c>,
    '''   <c>YDisplayLayer.QRMODE_UPCASE_ECCM</c>, <c>YDisplayLayer.QRMODE_UPCASE_ECCL</c>.
    ''' </param>
    ''' <param name="zoom">
    '''   the magnification factor, between 0 (not displayed) and 16
    '''   (each point of the QR code is represented by 16x16 pixels on the screen).
    ''' </param>
    ''' <param name="text">
    '''   the text to encode in the QR code
    ''' </param>
    ''' <returns>
    '''   the size of one side of the QR code in pixels if successful.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawQRCode(x As Integer, y As Integer, mode As Y_QRMODE, zoom As Integer, text As String) As Integer
      Dim content As Byte() = New Byte(){}
      Dim contentLen As Integer = 0
      Dim destname As String
      Dim json As Byte() = New Byte(){}
      Dim qrSize As Integer = 0
      content = YAPI.DefaultEncoding.GetBytes(text)
      contentLen = (content).Length
      If (zoom = 0) Then
        REM // no need to send actual content for computing QR code size
        ReDim content(0-1)
      End If
      Me._display.flushLayers()
      destname = "layer" + Convert.ToString(Me._id) + ":Q" + Convert.ToString(mode) + "*" + Convert.ToString(zoom) + "," + Convert.ToString(contentLen) + "@" + Convert.ToString(x) + "," + Convert.ToString(y)
      json = Me._display._uploadEx(destname,content)
      If ((json).Length = 0) Then
        Me._display._throw(YAPI.IO_ERROR, "failed to receive size")
        Return YAPI.IO_ERROR
      End If
      qrSize = YAPI._atoi(Me._display._json_get_key(json, "size"))
      If (qrSize >= 999) Then
        Me._display._throw(YAPI.INVALID_ARGUMENT, "text is too large")
        Return YAPI.INVALID_ARGUMENT
      End If
      Return qrSize
    End Function

    '''*
    ''' <summary>
    '''   Draws a bitmap at the specified position.
    ''' <para>
    '''   The bitmap is provided as a binary object,
    '''   where each pixel maps to a bit, from left to right and from top to bottom.
    '''   The most significant bit of each byte maps to the leftmost pixel, and the least
    '''   significant bit maps to the rightmost pixel. Bits set to 1 are drawn using the
    '''   layer selected pen color. Bits set to 0 are drawn using the specified background
    '''   color, unless <c>NO_INK</c> (-1) is specified, in which case they are not
    '''   drawn at all (as if transparent).
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the left of the bitmap, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the top of the bitmap, in pixels
    ''' </param>
    ''' <param name="w">
    '''   the width of the bitmap, in pixels
    ''' </param>
    ''' <param name="bitmap">
    '''   a binary object
    ''' </param>
    ''' <param name="bgcol">
    '''   the RGB background color to use for zero bits, as a 24-bit RGB value,
    '''   or one of the constants <c>NO_INK</c>, <c>FG_INK</c> or <c>BG_INK</c>
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawBitmap(x As Integer, y As Integer, w As Integer, bitmap As Byte(), bgcol As Integer) As Integer
      Dim destname As String
      Dim r As Integer = 0
      Dim g As Integer = 0
      Dim b As Integer = 0
      Dim rgbcol As String
      If ((w < 0) OrElse (w > 512)) Then
        Me._display._throw(YAPI.INVALID_ARGUMENT, "bitmap width must be in range 1..512")
        Return YAPI.INVALID_ARGUMENT
      End If
      Me._display.flushLayers()
      If (bgcol <= 255) Then
        If (bgcol >= -1) Then
          REM // backward-compatible behaviour (gray level)
          rgbcol = "" + Convert.ToString(bgcol)
        Else
          REM // background color or foreground color
          If (bgcol <= -3) Then
            rgbcol = "#."
          Else
            rgbcol = "#-"
          End If
        End If
      Else
        REM // RGB color
        r = (((bgcol >> 20)) And (15))
        g = (((bgcol >> 12)) And (15))
        b = (((bgcol >> 4)) And (15))
        rgbcol = "#" + (r).ToString("x") + "" + (g).ToString("x") + "" + (b).ToString("x")
      End If
      destname = "layer" + Convert.ToString(Me._id) + ":" + Convert.ToString(w) + "," + rgbcol + "@" + Convert.ToString(x) + "," + Convert.ToString(y)
      Return Me._display.upload(destname,bitmap)
    End Function

    '''*
    ''' <summary>
    '''   Draws a color pixmap at the specified position.
    ''' <para>
    '''   The pixmap is provided as a binary
    '''   object, where each byte maps to one pixel. The 24 bit RGB value corresponding to each
    '''   byte value is defined in the palette provided as extra argument.
    '''   The palette maximal size is 8, and it is recommended to use the smallest possible
    '''   palette size to optimize the size of data to be sent to the display.
    '''   The height of the pixmap is implicitely given by the pixmap buffer size.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the left of the pixmap, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the top of the pixmap, in pixels
    ''' </param>
    ''' <param name="w">
    '''   the width of the pixmap, in pixels
    ''' </param>
    ''' <param name="pixmap">
    '''   a binary buffer where each byte maps to one pixel
    ''' </param>
    ''' <param name="palette">
    '''   an array of 24-bit RGB values, defining the color for each byte value in pixmap
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function drawPixmap(x As Integer, y As Integer, w As Integer, pixmap As Byte(), palette As List(Of Integer)) As Integer
      Dim gifimage As Byte() = New Byte(){}
      gifimage = Me._display.gifEncode(pixmap, palette, w, False)
      Return Me.drawGIF(x, y, gifimage)
    End Function

    '''*
    ''' <summary>
    '''   Moves the drawing pointer of this layer to the specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function moveTo(x As Integer, y As Integer) As Integer
      Return Me.command_push("@" + Convert.ToString(x) + "," + Convert.ToString(y))
    End Function

    '''*
    ''' <summary>
    '''   Draws a line from current drawing pointer position to the specified position.
    ''' <para>
    '''   The specified destination pixel is included in the line. The pointer position
    '''   is then moved to the end point of the line.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the end point of the line, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the end point of the line, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function lineTo(x As Integer, y As Integer) As Integer
      Return Me.command_flush("-" + Convert.ToString(x) + "," + Convert.ToString(y))
    End Function

    '''*
    ''' <summary>
    '''   Starts drawing a polygon with the first corner at the specified position.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function polygonStart(x As Integer, y As Integer) As Integer
      Me._polyPrevX = x
      Me._polyPrevY = y
      Return Me.command_push("[" + Convert.ToString(x) + "," + Convert.ToString(y))
    End Function

    '''*
    ''' <summary>
    '''   Adds a point to the currently open polygon, previously opened using
    '''   <c>polygonStart</c>.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of layer to the new point, in pixels
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of layer to the new point, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function polygonAdd(x As Integer, y As Integer) As Integer
      Dim dx As Integer = 0
      Dim dy As Integer = 0
      dx = x - Me._polyPrevX
      dy = y - Me._polyPrevY
      Me._polyPrevX = x
      Me._polyPrevY = y
      Return Me.command_flush(";" + Convert.ToString(dx) + "," + Convert.ToString(dy))
    End Function

    '''*
    ''' <summary>
    '''   Closes the currently open polygon, fill its content the fill color currently
    '''   selected for the layer, and draw its outline using the selected line color.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function polygonEnd() As Integer
      Return Me.command_flush("]")
    End Function

    '''*
    ''' <summary>
    '''   Outputs a message in the console area, and advances the console pointer accordingly.
    ''' <para>
    '''   The console pointer position is automatically moved to the beginning
    '''   of the next line when a newline character is met, or when the right margin
    '''   is hit. When the new text to display extends below the lower margin, the
    '''   console area is automatically scrolled up.
    ''' </para>
    ''' </summary>
    ''' <param name="text">
    '''   the message to display
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function consoleOut(text As String) As Integer
      Dim textlen As Integer = 0
      Dim destname As String
      textlen = (text).Length
      If (textlen > 60) Then
        If (textlen > 1000) Then
          Me._display._throw(YAPI.INVALID_ARGUMENT, "text too large (max 1000 characters)")
          Return YAPI.INVALID_ARGUMENT
        End If
        Me._display.flushLayers()
        destname = "layer" + Convert.ToString(Me._id) + ":!"
        Return Me._display.upload(destname,YAPI.DefaultEncoding.GetBytes(text))
      End If
      Return Me.command_flush("!" + text + "" + Chr(27))
    End Function

    '''*
    ''' <summary>
    '''   Sets up display margins for the <c>consoleOut</c> function.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="x1">
    '''   the distance from left of layer to the left margin, in pixels
    ''' </param>
    ''' <param name="y1">
    '''   the distance from top of layer to the top margin, in pixels
    ''' </param>
    ''' <param name="x2">
    '''   the distance from left of layer to the right margin, in pixels
    ''' </param>
    ''' <param name="y2">
    '''   the distance from top of layer to the bottom margin, in pixels
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function setConsoleMargins(x1 As Integer, y1 As Integer, x2 As Integer, y2 As Integer) As Integer
      Return Me.command_push("m" + Convert.ToString(x1) + "," + Convert.ToString(y1) + "," + Convert.ToString(x2) + "," + Convert.ToString(y2))
    End Function

    '''*
    ''' <summary>
    '''   Sets up the background color used by the <c>clearConsole</c> function and by
    '''   the console scrolling feature.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="bgcol">
    '''   the background gray level to use when scrolling (0 = black,
    '''   255 = white), or -1 for transparent
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function setConsoleBackground(bgcol As Integer) As Integer
      Return Me.command_push("b" + Convert.ToString(bgcol))
    End Function

    '''*
    ''' <summary>
    '''   Sets up the wrapping behavior used by the <c>consoleOut</c> function.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="wordwrap">
    '''   <c>true</c> to wrap only between words,
    '''   <c>false</c> to wrap on the last column anyway.
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function setConsoleWordWrap(wordwrap As Boolean) As Integer
      Return Me.command_push("w" + YAPI._boolToStr(wordwrap))
    End Function

    '''*
    ''' <summary>
    '''   Blanks the console area within console margins, and resets the console pointer
    '''   to the upper left corner of the console.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function clearConsole() As Integer
      Return Me.command_flush("^")
    End Function

    '''*
    ''' <summary>
    '''   Sets the position of the layer relative to the display upper left corner.
    ''' <para>
    '''   When smooth scrolling is used, the display offset of the layer is
    '''   automatically updated during the next milliseconds to animate the move of the layer.
    ''' </para>
    ''' </summary>
    ''' <param name="x">
    '''   the distance from left of display to the upper left corner of the layer
    ''' </param>
    ''' <param name="y">
    '''   the distance from top of display to the upper left corner of the layer
    ''' </param>
    ''' <param name="scrollTime">
    '''   number of milliseconds to use for smooth scrolling, or
    '''   0 if the scrolling should be immediate.
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function setLayerPosition(x As Integer, y As Integer, scrollTime As Integer) As Integer
      Return Me.command_flush("#" + Convert.ToString(x) + "," + Convert.ToString(y) + "," + Convert.ToString(scrollTime))
    End Function

    '''*
    ''' <summary>
    '''   Hides the layer.
    ''' <para>
    '''   The state of the layer is preserved but the layer is not displayed
    '''   on the screen until the next call to <c>unhide()</c>. Hiding the layer can positively
    '''   affect the drawing speed, since it postpones the rendering until all operations are
    '''   completed (double-buffering).
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function hide() As Integer
      Me.command_push("h")
      Me._hidden = True
      Return Me.flush_now()
    End Function

    '''*
    ''' <summary>
    '''   Shows the layer.
    ''' <para>
    '''   Shows the layer again after a hide command.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function unhide() As Integer
      Me._hidden = False
      Return Me.command_flush("s")
    End Function

    '''*
    ''' <summary>
    '''   Gets parent YDisplay.
    ''' <para>
    '''   Returns the parent YDisplay object of the current YDisplayLayer.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an <c>YDisplay</c> object
    ''' </returns>
    '''/
    Public Overridable Function get_display() As YDisplay
      Return Me._display
    End Function

    '''*
    ''' <summary>
    '''   Returns the display width, in pixels.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the display width, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns YDisplayLayer.DISPLAYWIDTH_INVALID.
    ''' </para>
    '''/
    Public Overridable Function get_displayWidth() As Integer
      Return Me._display.get_displayWidth()
    End Function

    '''*
    ''' <summary>
    '''   Returns the display height, in pixels.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the display height, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns YDisplayLayer.DISPLAYHEIGHT_INVALID.
    ''' </para>
    '''/
    Public Overridable Function get_displayHeight() As Integer
      Return Me._display.get_displayHeight()
    End Function

    '''*
    ''' <summary>
    '''   Returns the width of the layers to draw on, in pixels.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the width of the layers to draw on, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns YDisplayLayer.LAYERWIDTH_INVALID.
    ''' </para>
    '''/
    Public Overridable Function get_layerWidth() As Integer
      Return Me._display.get_layerWidth()
    End Function

    '''*
    ''' <summary>
    '''   Returns the height of the layers to draw on, in pixels.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the height of the layers to draw on, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns YDisplayLayer.LAYERHEIGHT_INVALID.
    ''' </para>
    '''/
    Public Overridable Function get_layerHeight() As Integer
      Return Me._display.get_layerHeight()
    End Function



    REM --- (end of generated code: YDisplayLayer public methods declaration)

    Private _display As YDisplay = Nothing
    Private _id As Integer = -1

    Public Sub New(parent As YDisplay, id As Integer)
      Me._display = parent
      Me._id = id
      Me._cmdbuff = ""
      REM --- (generated code: YDisplayLayer attributes initialization)
      _cmdbuff = ""
      _hidden = False
      _polyPrevX = 0
      _polyPrevY = 0
      REM --- (end of generated code: YDisplayLayer attributes initialization)
    End Sub

  End Class

  REM --- (generated code: YDisplayLayer functions)


  REM --- (end of generated code: YDisplayLayer functions)



  REM --- (generated code: YDisplay class start)

  '''*
  ''' <summary>
  '''   The <c>YDisplay</c> class allows to drive Yoctopuce displays.
  ''' <para>
  '''   Yoctopuce display interface has been designed to easily
  '''   show information and images. The device provides built-in
  '''   multi-layer rendering. Layers can be drawn offline, individually,
  '''   and freely moved on the display. It can also replay recorded
  '''   sequences (animations).
  ''' </para>
  ''' <para>
  '''   In order to draw on the screen, you should use the
  '''   <c>display.get_displayLayer</c> method to retrieve the layer(s) on
  '''   which you want to draw, and then use methods defined in
  '''   <c>YDisplayLayer</c> to draw on the layers.
  ''' </para>
  ''' </summary>
  '''/
  Public Class YDisplay
    Inherits YFunction
    REM --- (end of generated code: YDisplay class start)

    REM --- (generated code: YDisplay definitions)
    Public Const ENABLED_FALSE As Integer = 0
    Public Const ENABLED_TRUE As Integer = 1
    Public Const ENABLED_INVALID As Integer = -1
    Public Const STARTUPSEQ_INVALID As String = YAPI.INVALID_STRING
    Public Const BRIGHTNESS_INVALID As Integer = YAPI.INVALID_UINT
    Public Const AUTOINVERTDELAY_INVALID As Integer = YAPI.INVALID_UINT
    Public Const ORIENTATION_LEFT As Integer = 0
    Public Const ORIENTATION_UP As Integer = 1
    Public Const ORIENTATION_RIGHT As Integer = 2
    Public Const ORIENTATION_DOWN As Integer = 3
    Public Const ORIENTATION_INVALID As Integer = -1
    Public Const DISPLAYPANEL_INVALID As String = YAPI.INVALID_STRING
    Public Const DISPLAYWIDTH_INVALID As Integer = YAPI.INVALID_UINT
    Public Const DISPLAYHEIGHT_INVALID As Integer = YAPI.INVALID_UINT
    Public Const DISPLAYTYPE_MONO As Integer = 0
    Public Const DISPLAYTYPE_EPAPER_BW As Integer = 1
    Public Const DISPLAYTYPE_EPAPER_BWR As Integer = 2
    Public Const DISPLAYTYPE_EPAPER_BWRY As Integer = 3
    Public Const DISPLAYTYPE_INVALID As Integer = -1
    Public Const LAYERWIDTH_INVALID As Integer = YAPI.INVALID_UINT
    Public Const LAYERHEIGHT_INVALID As Integer = YAPI.INVALID_UINT
    Public Const LAYERCOUNT_INVALID As Integer = YAPI.INVALID_UINT
    Public Const COMMAND_INVALID As String = YAPI.INVALID_STRING
    REM --- (end of generated code: YDisplay definitions)

    REM --- (generated code: YDisplay attributes declaration)
    Protected _enabled As Integer
    Protected _startupSeq As String
    Protected _brightness As Integer
    Protected _autoInvertDelay As Integer
    Protected _orientation As Integer
    Protected _displayPanel As String
    Protected _displayWidth As Integer
    Protected _displayHeight As Integer
    Protected _displayType As Integer
    Protected _layerWidth As Integer
    Protected _layerHeight As Integer
    Protected _layerCount As Integer
    Protected _command As String
    Protected _valueCallbackDisplay As YDisplayValueCallback
    Protected _allDisplayLayers As List(Of YDisplayLayer)
    Protected _frozenUntil As Long
    Protected _recording As Boolean
    Protected _sequence As String
    REM --- (end of generated code: YDisplay attributes declaration)

    Public Sub New(ByVal func As String)
      MyBase.New(func)
      _className = "Display"
      REM --- (generated code: YDisplay attributes initialization)
      _enabled = ENABLED_INVALID
      _startupSeq = STARTUPSEQ_INVALID
      _brightness = BRIGHTNESS_INVALID
      _autoInvertDelay = AUTOINVERTDELAY_INVALID
      _orientation = ORIENTATION_INVALID
      _displayPanel = DISPLAYPANEL_INVALID
      _displayWidth = DISPLAYWIDTH_INVALID
      _displayHeight = DISPLAYHEIGHT_INVALID
      _displayType = DISPLAYTYPE_INVALID
      _layerWidth = LAYERWIDTH_INVALID
      _layerHeight = LAYERHEIGHT_INVALID
      _layerCount = LAYERCOUNT_INVALID
      _command = COMMAND_INVALID
      _valueCallbackDisplay = Nothing
      _allDisplayLayers = New List(Of YDisplayLayer)()
      _frozenUntil = 0
      REM --- (end of generated code: YDisplay attributes initialization)
    End Sub

    REM --- (generated code: YDisplay private methods declaration)

    Protected Overrides Function _parseAttr(ByRef json_val As YJSONObject) As Integer
      If json_val.has("enabled") Then
        If (json_val.getInt("enabled") > 0) Then _enabled = 1 Else _enabled = 0
      End If
      If json_val.has("startupSeq") Then
        _startupSeq = json_val.getString("startupSeq")
      End If
      If json_val.has("brightness") Then
        _brightness = CInt(json_val.getLong("brightness"))
      End If
      If json_val.has("autoInvertDelay") Then
        _autoInvertDelay = CInt(json_val.getLong("autoInvertDelay"))
      End If
      If json_val.has("orientation") Then
        _orientation = CInt(json_val.getLong("orientation"))
      End If
      If json_val.has("displayPanel") Then
        _displayPanel = json_val.getString("displayPanel")
      End If
      If json_val.has("displayWidth") Then
        _displayWidth = CInt(json_val.getLong("displayWidth"))
      End If
      If json_val.has("displayHeight") Then
        _displayHeight = CInt(json_val.getLong("displayHeight"))
      End If
      If json_val.has("displayType") Then
        _displayType = CInt(json_val.getLong("displayType"))
      End If
      If json_val.has("layerWidth") Then
        _layerWidth = CInt(json_val.getLong("layerWidth"))
      End If
      If json_val.has("layerHeight") Then
        _layerHeight = CInt(json_val.getLong("layerHeight"))
      End If
      If json_val.has("layerCount") Then
        _layerCount = CInt(json_val.getLong("layerCount"))
      End If
      If json_val.has("command") Then
        _command = json_val.getString("command")
      End If
      Return MyBase._parseAttr(json_val)
    End Function

    REM --- (end of generated code: YDisplay private methods declaration)

    REM --- (generated code: YDisplay public methods declaration)
    '''*
    ''' <summary>
    '''   Returns true if the screen is powered, false otherwise.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   either <c>YDisplay.ENABLED_FALSE</c> or <c>YDisplay.ENABLED_TRUE</c>, according to true if the
    '''   screen is powered, false otherwise
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.ENABLED_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_enabled() As Integer
      Dim res As Integer
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return ENABLED_INVALID
        End If
      End If
      res = Me._enabled
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the power state of the display.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   either <c>YDisplay.ENABLED_FALSE</c> or <c>YDisplay.ENABLED_TRUE</c>, according to the power state
    '''   of the display
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_enabled(ByVal newval As Integer) As Integer
      Dim rest_val As String
      If (newval > 0) Then rest_val = "1" Else rest_val = "0"
      Return _setAttr("enabled", rest_val)
    End Function
    '''*
    ''' <summary>
    '''   Returns the name of the sequence to play when the displayed is powered on.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a string corresponding to the name of the sequence to play when the displayed is powered on
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.STARTUPSEQ_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_startupSeq() As String
      Dim res As String
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return STARTUPSEQ_INVALID
        End If
      End If
      res = Me._startupSeq
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the name of the sequence to play when the display is powered on.
    ''' <para>
    '''   Remember to call the <c>saveToFlash()</c> method of the module if the
    '''   modification must be kept.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   a string corresponding to the name of the sequence to play when the display is powered on
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_startupSeq(ByVal newval As String) As Integer
      Dim rest_val As String
      rest_val = newval
      Return _setAttr("startupSeq", rest_val)
    End Function
    '''*
    ''' <summary>
    '''   Returns the luminosity of the  module informative LEDs (from 0 to 100).
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the luminosity of the  module informative LEDs (from 0 to 100)
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.BRIGHTNESS_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_brightness() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return BRIGHTNESS_INVALID
        End If
      End If
      res = Me._brightness
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the brightness of the display.
    ''' <para>
    '''   The parameter is a value between 0 and
    '''   100. Remember to call the <c>saveToFlash()</c> method of the module if the
    '''   modification must be kept.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   an integer corresponding to the brightness of the display
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_brightness(ByVal newval As Integer) As Integer
      Dim rest_val As String
      rest_val = Ltrim(Str(newval))
      Return _setAttr("brightness", rest_val)
    End Function
    '''*
    ''' <summary>
    '''   Returns the interval between automatic display inversions, or 0 if automatic
    '''   inversion is disabled.
    ''' <para>
    '''   Using the automatic inversion mechanism reduces the
    '''   burn-in that occurs on OLED screens over long periods when the same content
    '''   remains displayed on the screen.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the interval between automatic display inversions, or 0 if automatic
    '''   inversion is disabled
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.AUTOINVERTDELAY_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_autoInvertDelay() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return AUTOINVERTDELAY_INVALID
        End If
      End If
      res = Me._autoInvertDelay
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the interval between automatic display inversions.
    ''' <para>
    '''   The parameter is the number of seconds, or 0 to disable automatic inversion.
    '''   Using the automatic inversion mechanism reduces the burn-in that occurs on OLED
    '''   screens over long periods when the same content remains displayed on the screen.
    '''   Remember to call the <c>saveToFlash()</c> method of the module if the
    '''   modification must be kept.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   an integer corresponding to the interval between automatic display inversions
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_autoInvertDelay(ByVal newval As Integer) As Integer
      Dim rest_val As String
      rest_val = Ltrim(Str(newval))
      Return _setAttr("autoInvertDelay", rest_val)
    End Function
    '''*
    ''' <summary>
    '''   Returns the currently selected display orientation.
    ''' <para>
    '''   The orientation is defined as the side of the screen where the
    '''   USB connector (for OLED displays) or the ribbon cable (for ePaper panels) is located when the
    '''   display is up straight.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a value among <c>YDisplay.ORIENTATION_LEFT</c>, <c>YDisplay.ORIENTATION_UP</c>,
    '''   <c>YDisplay.ORIENTATION_RIGHT</c> and <c>YDisplay.ORIENTATION_DOWN</c> corresponding to the
    '''   currently selected display orientation
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.ORIENTATION_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_orientation() As Integer
      Dim res As Integer
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return ORIENTATION_INVALID
        End If
      End If
      res = Me._orientation
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the display orientation.
    ''' <para>
    '''   he orientation is defined as the side of the screen where the
    '''   USB connector (for OLED displays) or the ribbon cable (for ePaper panels) is located when the
    '''   display is up straight. Remember to call the <c>saveToFlash()</c>
    '''   method of the module if the modification must be kept.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   a value among <c>YDisplay.ORIENTATION_LEFT</c>, <c>YDisplay.ORIENTATION_UP</c>,
    '''   <c>YDisplay.ORIENTATION_RIGHT</c> and <c>YDisplay.ORIENTATION_DOWN</c> corresponding to the display orientation
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_orientation(ByVal newval As Integer) As Integer
      Dim rest_val As String
      Dim res As Integer
      rest_val = Ltrim(Str(newval))
      res = _setAttr("orientation", rest_val)
      _clearLazyCache()
      Return res
    End Function
    '''*
    ''' <summary>
    '''   Returns the exact model of the display panel.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a string corresponding to the exact model of the display panel
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.DISPLAYPANEL_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_displayPanel() As String
      Dim res As String
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return DISPLAYPANEL_INVALID
        End If
      End If
      res = Me._displayPanel
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Changes the model of display to match the connected display panel.
    ''' <para>
    '''   Value examples:  "E2_266_KS0_C1" , "E2_290_QS_0F22 , "E2_370_KS_0C1", "E2_417_KS_0D0" etc..
    '''   This function has no effect if the module does not support the selected
    '''   display panel. Remember to call the <c>saveToFlash()</c>
    '''   method of the module if the modification must be kept.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="newval">
    '''   a string corresponding to the model of display to match the connected display panel
    ''' </param>
    ''' <para>
    ''' </para>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Function set_displayPanel(ByVal newval As String) As Integer
      Dim rest_val As String
      Dim res As Integer
      rest_val = newval
      res = _setAttr("displayPanel", rest_val)
      _clearLazyCache()
      Return res
    End Function
    '''*
    ''' <summary>
    '''   Returns the display width, in pixels.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the display width, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.DISPLAYWIDTH_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_displayWidth() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return DISPLAYWIDTH_INVALID
        End If
      End If
      res = Me._displayWidth
      Return res
    End Function

    '''*
    ''' <summary>
    '''   Returns the display height, in pixels.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the display height, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.DISPLAYHEIGHT_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_displayHeight() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return DISPLAYHEIGHT_INVALID
        End If
      End If
      res = Me._displayHeight
      Return res
    End Function

    '''*
    ''' <summary>
    '''   Returns the display type: monochrome OLED, black and white ePaper, color ePaper, and so on.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a value among <c>YDisplay.DISPLAYTYPE_MONO</c>, <c>YDisplay.DISPLAYTYPE_EPAPER_BW</c>,
    '''   <c>YDisplay.DISPLAYTYPE_EPAPER_BWR</c> and <c>YDisplay.DISPLAYTYPE_EPAPER_BWRY</c> corresponding to
    '''   the display type: monochrome OLED, black and white ePaper, color ePaper, and so on
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.DISPLAYTYPE_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_displayType() As Integer
      Dim res As Integer
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return DISPLAYTYPE_INVALID
        End If
      End If
      res = Me._displayType
      Return res
    End Function

    '''*
    ''' <summary>
    '''   Returns the width of the layers to draw on, in pixels.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the width of the layers to draw on, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.LAYERWIDTH_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_layerWidth() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return LAYERWIDTH_INVALID
        End If
      End If
      res = Me._layerWidth
      Return res
    End Function

    '''*
    ''' <summary>
    '''   Returns the height of the layers to draw on, in pixels.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the height of the layers to draw on, in pixels
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.LAYERHEIGHT_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_layerHeight() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return LAYERHEIGHT_INVALID
        End If
      End If
      res = Me._layerHeight
      Return res
    End Function

    '''*
    ''' <summary>
    '''   Returns the number of available layers to draw on.
    ''' <para>
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   an integer corresponding to the number of available layers to draw on
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.LAYERCOUNT_INVALID</c>.
    ''' </para>
    '''/
    Public Function get_layerCount() As Integer
      Dim res As Integer = 0
      If (Me._cacheExpiration = 0) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return LAYERCOUNT_INVALID
        End If
      End If
      res = Me._layerCount
      Return res
    End Function

    Public Function get_command() As String
      Dim res As String
      If (Me._cacheExpiration <= YAPI.GetTickCount()) Then
        If (Me.load(YAPI._yapiContext.GetCacheValidity()) <> YAPI.SUCCESS) Then
          Return COMMAND_INVALID
        End If
      End If
      res = Me._command
      Return res
    End Function


    Public Function set_command(ByVal newval As String) As Integer
      Dim rest_val As String
      rest_val = newval
      Return _setAttr("command", rest_val)
    End Function
    '''*
    ''' <summary>
    '''   Retrieves a display for a given identifier.
    ''' <para>
    '''   The identifier can be specified using several formats:
    ''' </para>
    ''' <para>
    ''' </para>
    ''' <para>
    '''   - FunctionLogicalName
    ''' </para>
    ''' <para>
    '''   - ModuleSerialNumber.FunctionIdentifier
    ''' </para>
    ''' <para>
    '''   - ModuleSerialNumber.FunctionLogicalName
    ''' </para>
    ''' <para>
    '''   - ModuleLogicalName.FunctionIdentifier
    ''' </para>
    ''' <para>
    '''   - ModuleLogicalName.FunctionLogicalName
    ''' </para>
    ''' <para>
    ''' </para>
    ''' <para>
    '''   This function does not require that the display is online at the time
    '''   it is invoked. The returned object is nevertheless valid.
    '''   Use the method <c>YDisplay.isOnline()</c> to test if the display is
    '''   indeed online at a given time. In case of ambiguity when looking for
    '''   a display by logical name, no error is notified: the first instance
    '''   found is returned. The search is performed first by hardware name,
    '''   then by logical name.
    ''' </para>
    ''' <para>
    '''   If a call to this object's is_online() method returns FALSE although
    '''   you are certain that the matching device is plugged, make sure that you did
    '''   call registerHub() at application initialization time.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="func">
    '''   a string that uniquely characterizes the display, for instance
    '''   <c>YD128X32.display</c>.
    ''' </param>
    ''' <returns>
    '''   a <c>YDisplay</c> object allowing you to drive the display.
    ''' </returns>
    '''/
    Public Shared Function FindDisplay(func As String) As YDisplay
      Dim obj As YDisplay
      obj = CType(YFunction._FindFromCache("Display", func), YDisplay)
      If ((obj Is Nothing)) Then
        obj = New YDisplay(func)
        YFunction._AddToCache("Display", func, obj)
      End If
      Return obj
    End Function

    '''*
    ''' <summary>
    '''   Registers the callback function that is invoked on every change of advertised value.
    ''' <para>
    '''   The callback is then invoked only during the execution of <c>ySleep</c> or <c>yHandleEvents</c>.
    '''   This provides control over the time when the callback is triggered. For good responsiveness,
    '''   remember to call one of these two functions periodically. The callback is called once juste after beeing
    '''   registered, passing the current advertised value  of the function, provided that it is not an empty string.
    '''   To unregister a callback, pass a Nothing pointer as argument.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="callback">
    '''   the callback function to call, or a Nothing pointer. The callback function should take two
    '''   arguments: the function object of which the value has changed, and the character string describing
    '''   the new advertised value.
    ''' @noreturn
    ''' </param>
    '''/
    Public Overloads Function registerValueCallback(callback As YDisplayValueCallback) As Integer
      Dim val As String
      If (Not (callback Is Nothing)) Then
        YFunction._UpdateValueCallbackList(Me, True)
      Else
        YFunction._UpdateValueCallbackList(Me, False)
      End If
      Me._valueCallbackDisplay = callback
      REM // Immediately invoke value callback with current value
      If (Not (callback Is Nothing) AndAlso Me.isOnline()) Then
        val = Me._advertisedValue
        If (Not (val = "")) Then
          Me._invokeValueCallback(val)
        End If
      End If
      Return 0
    End Function

    Public Overrides Function _invokeValueCallback(value As String) As Integer
      If (Not (Me._valueCallbackDisplay Is Nothing)) Then
        Me._valueCallbackDisplay(Me, value)
      Else
        MyBase._invokeValueCallback(value)
      End If
      Return 0
    End Function

    Public Overridable Function sendCommand(cmd As String) As Integer
      If (Not (Me._recording)) Then
        Return Me.set_command(cmd)
      End If
      Me._sequence = "" + Me._sequence + "" + cmd + "" + vbLf + ""
      Return YAPI.SUCCESS
    End Function

    Public Overridable Function flushLayers() As Integer
      Dim ii_0 As Integer
      For ii_0 = 0 To Me._allDisplayLayers.Count - 1
        If (Me._allDisplayLayers(ii_0).must_be_flushed()) Then
          Me._allDisplayLayers(ii_0).flush_now()
        End If
      Next ii_0
      Return YAPI.SUCCESS
    End Function

    Public Overridable Function resetHiddenLayerFlags() As Integer
      Dim ii_0 As Integer
      For ii_0 = 0 To Me._allDisplayLayers.Count - 1
        Me._allDisplayLayers(ii_0).resetHiddenFlag()
      Next ii_0
      Return YAPI.SUCCESS
    End Function

    Public Overridable Function isFrozen() As Boolean
      If (Me._frozenUntil = 0) Then
        Return False
      End If
      If (Me._frozenUntil <= YAPI.GetTickCount()) Then
        Me._frozenUntil = 0
        Return False
      End If
      Return True
    End Function

    '''*
    ''' <summary>
    '''   Returns the fast refresh usage policy in use (ePaper displays only).
    ''' <para>
    '''   This setting is combined with the regenerate policy to determine when the screen
    '''   should be updated using a fast update versus or regenerated using a slower,
    '''   flickering full refresh.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a value among the <c>YDisplay.FASTREFRESH</c> enumeration
    '''   (<c>YDisplay.FASTREFRESH_WHENEVER_POSSIBLE</c>,
    '''   <c>YDisplay.FASTREFRESH_WHENEVER_SUPPORTED</c>,
    '''   <c>YDisplay.FASTREFRESH_NEVER</c>).
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.FASTREFRESH_INVALID</c>.
    ''' </para>
    '''/
    Public Overridable Function get_fastRefreshPolicy() As Y_FASTREFRESH
      Dim combined As Integer = 0
      Dim fmod As Integer = 0
      combined = Me.get_brightness()
      If (combined < 0) Then
        Return Y_FASTREFRESH.INVALID
      End If
      fmod = (combined \ 25)
      If (fmod >= 2) Then
        fmod = fmod - 2
      End If
      Return CType(fmod, Y_FASTREFRESH)
    End Function

    '''*
    ''' <summary>
    '''   Returns the display regeneration minimal frequency (ePaper displays only).
    ''' <para>
    '''   This setting is combined with the fast refresh usage policy to determine
    '''   when the screen should be updated using a fast update versus or regenerated
    '''   using a slower, flickering full refresh. To change the display regeneration minimal
    '''   frequency, use methode <c>set_fastRefreshPolicy()</c>.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a value among the <c>YDisplay.REGENERATE</c> enumeration
    '''   (<c>YDisplay.REGENERATE_ON_REQUEST_ONLY</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_DAY</c>, <c>YDisplay.REGENERATE_EVERY_12H</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_6H</c>, <c>YDisplay.REGENERATE_EVERY_3H</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_2H</c>, <c>YDisplay.REGENERATE_EVERY_HOUR</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_30MIN</c>, <c>YDisplay.REGENERATE_EVERY_15MIN</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_480</c>, <c>YDisplay.REGENERATE_EVERY_432</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_360</c>, <c>YDisplay.REGENERATE_EVERY_288</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_240</c>, <c>YDisplay.REGENERATE_EVERY_192</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_144</c>, <c>YDisplay.REGENERATE_EVERY_96</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_48</c>, <c>YDisplay.REGENERATE_EVERY_36</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_24</c>, <c>YDisplay.REGENERATE_EVERY_12</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_10</c>, <c>YDisplay.REGENERATE_EVERY_8</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_6</c>, <c>YDisplay.REGENERATE_EVERY_4</c>,
    '''   <c>YDisplay.REGENERATE_ALWAYS</c>).
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>YDisplay.REGENERATE_INVALID</c>.
    ''' </para>
    '''/
    Public Overridable Function get_regeneratePolicy() As Y_REGENERATE
      Dim combined As Integer = 0
      Dim fval As Integer = 0
      combined= Me.get_brightness()
      If (combined < 0) Then
        Return Y_REGENERATE.INVALID
      End If
      If (combined >= 100) Then
        fval = 25
      Else
        fval = (combined Mod 25)
      End If
      Return CType(fval, Y_REGENERATE)
    End Function

    '''*
    ''' <summary>
    '''   Changes the fast refresh usage policy and display regeneration minimal frequency
    '''   (ePaper displays only).
    ''' <para>
    '''   These settings jointly determine when the screen should be
    '''   updated using a fast update versus or regenerated using a slower, flickering full
    '''   refresh.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="fastRefresh">
    '''   a value among the <c>YDisplay.FASTREFRESH</c> enumeration
    '''   (<c>YDisplay.FASTREFRESH_WHENEVER_POSSIBLE</c>,
    '''   <c>YDisplay.FASTREFRESH_WHENEVER_SUPPORTED</c>,
    '''   <c>YDisplay.FASTREFRESH_NEVER</c>),
    '''   corresponding to the policy for using fast refresh.
    ''' </param>
    ''' <param name="regenerate">
    '''   a value among the enumeration <c>YRefFrame.REGENERATE</c>
    '''   (<c>YDisplay.REGENERATE_ON_REQUEST_ONLY</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_DAY</c>, <c>YDisplay.REGENERATE_EVERY_12H</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_6H</c>, <c>YDisplay.REGENERATE_EVERY_3H</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_2H</c>, <c>YDisplay.REGENERATE_EVERY_HOUR</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_30MIN</c>, <c>YDisplay.REGENERATE_EVERY_15MIN</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_480</c>, <c>YDisplay.REGENERATE_EVERY_432</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_360</c>, <c>YDisplay.REGENERATE_EVERY_288</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_240</c>, <c>YDisplay.REGENERATE_EVERY_192</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_144</c>, <c>YDisplay.REGENERATE_EVERY_96</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_48</c>, <c>YDisplay.REGENERATE_EVERY_36</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_24</c>, <c>YDisplay.REGENERATE_EVERY_12</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_10</c>, <c>YDisplay.REGENERATE_EVERY_8</c>,
    '''   <c>YDisplay.REGENERATE_EVERY_6</c>, <c>YDisplay.REGENERATE_EVERY_4</c>,
    '''   <c>YDisplay.REGENERATE_ALWAYS</c>),
    '''   corresponding to the display minimal regeneration frequency.
    ''' </param>
    ''' <para>
    '''   Remember to call the <c>saveToFlash()</c>
    '''   method of the module if the modification must be kept.
    ''' </para>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function set_fastRefreshPolicy(fastRefresh As Y_FASTREFRESH, regenerate As Y_REGENERATE) As Integer
      Dim combined As Integer = 0
      Dim fmod As Integer = 0
      Dim fval As Integer = 0
      fmod = fastRefresh
      fval = regenerate
      If ((fval = 25) OrElse (fmod = 2)) Then
        combined = 100
      Else
        combined = 50 + fmod * 25 + fval
      End If
      Return Me.set_brightness(combined)
    End Function

    '''*
    ''' <summary>
    '''   Clears the display screen and resets all display layers to their default state.
    ''' <para>
    '''   Using this function in a sequence will kill the sequence play-back. Do not use that
    '''   function to reset the display at sequence start-up.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function resetAll() As Integer
      Me.flushLayers()
      Me.resetHiddenLayerFlags()
      Return Me.sendCommand("Z")
    End Function

    '''*
    ''' <summary>
    '''   Forces an ePaper screen to perform a regenerative update using the slow
    '''   update method.
    ''' <para>
    '''   Periodic use of the slow method (total panel update with
    '''   multiple inversions) prevents ghosting effects and improves contrast.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function regenerateDisplay() As Integer
      Return Me.sendCommand("z")
    End Function

    '''*
    ''' <summary>
    '''   Returns the current state of an ePaper display, specifically to
    '''   determine whether an update is in progress or whether a
    '''   configuration issue has been detected.
    ''' <para>
    '''   If a display configuration
    '''   error has been detected, the error message can be retrieved.
    ''' </para>
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="errmsg">
    '''   a string passed by reference to receive the error message.
    ''' </param>
    ''' <returns>
    '''   a value among the enumeration <c>YDisplay.DISPLAYSTATE</c>
    '''   (<c>YDisplay.DISPLAYSTATE_FAILURE</c>, <c>YDisplay.DISPLAYSTATE_OFF</c>,
    '''   <c>YDisplay.DISPLAYSTATE_POWERING</c>, <c>YDisplay.DISPLAYSTATE_IDLE</c>,
    '''   <c>YDisplay.DISPLAYSTATE_REFRESHING</c>)
    '''   corresponding to the current display state.
    ''' </returns>
    '''/
    Public Overridable Function get_ePaperState(ByRef errmsg As String) As Y_DISPLAYSTATE
      Dim json As Byte() = New Byte(){}
      Dim dispError As String
      Dim dispState As Integer = 0

      If (Me.get_displayType() = DISPLAYTYPE_MONO) Then
        errmsg = "Not an ePaper display"
        Return CType(0, Y_DISPLAYSTATE)
      End If
      json = Me._download("disp.json")
      If ((json).Length = 0) Then
        errmsg = Me.get_errorMessage()
        Return CType(0, Y_DISPLAYSTATE)
      Else
        dispError = Me._json_get_string(Me._get_json_path(json, "err"))
        errmsg = dispError
        If ((dispError).Length > 0) Then
          Return CType(0, Y_DISPLAYSTATE)
        End If
        dispState = YAPI._atoi(Me._json_get_key(json, "state"))
        If (dispState > 10) Then
          Return CType(4, Y_DISPLAYSTATE)
        End If
        If (dispState = 10) Then
          Return CType(3, Y_DISPLAYSTATE)
        End If
        If (dispState > 0) Then
          Return CType(2, Y_DISPLAYSTATE)
        End If
      End If
      Return CType(1, Y_DISPLAYSTATE)
    End Function

    '''*
    ''' <summary>
    '''   Disables screen refresh for a short period of time.
    ''' <para>
    '''   The combination of
    '''   <c>postponeRefresh</c> and <c>triggerRefresh</c> can be used as an
    '''   alternative to double-buffering to avoid flickering during display updates.
    ''' </para>
    ''' </summary>
    ''' <param name="duration">
    '''   duration of deactivation in milliseconds (max. 30 seconds)
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function postponeRefresh(duration As Integer) As Integer
      Me._frozenUntil = YAPI.GetTickCount() + duration
      Return Me.sendCommand("H" + Convert.ToString(duration))
    End Function

    '''*
    ''' <summary>
    '''   Triggers an immediate screen refresh.
    ''' <para>
    '''   The combination of
    '''   <c>postponeRefresh</c> and <c>triggerRefresh</c> can be used as an
    '''   alternative to double-buffering to avoid flickering during display updates.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function triggerRefresh() As Integer
      Me._frozenUntil = 0
      Me.flushLayers()
      Return Me.sendCommand("H0")
    End Function

    '''*
    ''' <summary>
    '''   Smoothly changes the brightness of the screen to produce a fade-in or fade-out
    '''   effect.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="brightness">
    '''   the new screen brightness
    ''' </param>
    ''' <param name="duration">
    '''   duration of the brightness transition, in milliseconds.
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function fade(brightness As Integer, duration As Integer) As Integer
      Me.flushLayers()
      Return Me.sendCommand("+" + Convert.ToString(brightness) + "," + Convert.ToString(duration))
    End Function

    '''*
    ''' <summary>
    '''   Starts to record all display commands into a sequence, for later replay.
    ''' <para>
    '''   The name used to store the sequence is specified when calling
    '''   <c>saveSequence()</c>, once the recording is complete.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function newSequence() As Integer
      Me.flushLayers()
      Me._sequence = ""
      Me._recording = True
      Return YAPI.SUCCESS
    End Function

    '''*
    ''' <summary>
    '''   Stops recording display commands and saves the sequence into the specified
    '''   file on the display internal memory.
    ''' <para>
    '''   The sequence can be later replayed
    '''   using <c>playSequence()</c>.
    ''' </para>
    ''' </summary>
    ''' <param name="sequenceName">
    '''   the name of the newly created sequence
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function saveSequence(sequenceName As String) As Integer
      Me.flushLayers()
      Me._recording = False
      Me._upload(sequenceName, YAPI.DefaultEncoding.GetBytes(Me._sequence))
      REM //We need to use YPRINTF("") for Objective-C
      Me._sequence = ""
      Return YAPI.SUCCESS
    End Function

    '''*
    ''' <summary>
    '''   Replays a display sequence previously recorded using
    '''   <c>newSequence()</c> and <c>saveSequence()</c>.
    ''' <para>
    ''' </para>
    ''' </summary>
    ''' <param name="sequenceName">
    '''   the name of the newly created sequence
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function playSequence(sequenceName As String) As Integer
      Me.flushLayers()
      Return Me.sendCommand("S" + sequenceName)
    End Function

    '''*
    ''' <summary>
    '''   Waits for a specified delay (in milliseconds) before playing next
    '''   commands in current sequence.
    ''' <para>
    '''   This method can be used while
    '''   recording a display sequence, to insert a timed wait in the sequence
    '''   (without any immediate effect). It can also be used dynamically while
    '''   playing a pre-recorded sequence, to suspend or resume the execution of
    '''   the sequence. To cancel a delay, call the same method with a zero delay.
    ''' </para>
    ''' </summary>
    ''' <param name="delay_ms">
    '''   the duration to wait, in milliseconds
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function pauseSequence(delay_ms As Integer) As Integer
      Me.flushLayers()
      Return Me.sendCommand("W" + Convert.ToString(delay_ms))
    End Function

    '''*
    ''' <summary>
    '''   Stops immediately any ongoing sequence replay.
    ''' <para>
    '''   The display is left as is.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function stopSequence() As Integer
      Me.flushLayers()
      Return Me.sendCommand("S")
    End Function

    '''*
    ''' <summary>
    '''   Uploads an arbitrary file (for instance a GIF file) to the display, to the
    '''   specified full path name.
    ''' <para>
    '''   If a file already exists with the same path name,
    '''   its content is overwritten.
    ''' </para>
    ''' </summary>
    ''' <param name="pathname">
    '''   path and name of the new file to create
    ''' </param>
    ''' <param name="content">
    '''   binary buffer with the content to set
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function upload(pathname As String, content As Byte()) As Integer
      Me.flushLayers()
      Return Me._upload(pathname, content)
    End Function

    '''*
    ''' <summary>
    '''   Copies the whole content of a layer to another layer.
    ''' <para>
    '''   The color and transparency
    '''   of all the pixels from the destination layer are set to match the source pixels.
    '''   This method only affects the displayed content, but does not change any
    '''   property of the layer object.
    '''   Note that layer 0 has no transparency support (it is always completely opaque).
    ''' </para>
    ''' </summary>
    ''' <param name="srcLayerId">
    '''   the identifier of the source layer (a number in range 0..layerCount-1)
    ''' </param>
    ''' <param name="dstLayerId">
    '''   the identifier of the destination layer (a number in range 0..layerCount-1)
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function copyLayerContent(srcLayerId As Integer, dstLayerId As Integer) As Integer
      Me.flushLayers()
      Return Me.sendCommand("o" + Convert.ToString(srcLayerId) + "," + Convert.ToString(dstLayerId))
    End Function

    '''*
    ''' <summary>
    '''   Swaps the whole content of two layers.
    ''' <para>
    '''   The color and transparency of all the pixels from
    '''   the two layers are swapped. This method only affects the displayed content, but does
    '''   not change any property of the layer objects. In particular, the visibility of each
    '''   layer stays unchanged. When used between one hidden layer and a visible layer,
    '''   this method makes it possible to easily implement double-buffering.
    '''   Note that layer 0 has no transparency support (it is always completely opaque).
    ''' </para>
    ''' </summary>
    ''' <param name="layerIdA">
    '''   the first layer (a number in range 0..layerCount-1)
    ''' </param>
    ''' <param name="layerIdB">
    '''   the second layer (a number in range 0..layerCount-1)
    ''' </param>
    ''' <returns>
    '''   <c>YAPI.SUCCESS</c> if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns a negative error code.
    ''' </para>
    '''/
    Public Overridable Function swapLayerContent(layerIdA As Integer, layerIdB As Integer) As Integer
      Me.flushLayers()
      Return Me.sendCommand("E" + Convert.ToString(layerIdA) + "," + Convert.ToString(layerIdB))
    End Function

    '''*
    ''' <summary>
    '''   Returns a YDisplayLayer object that can be used to draw on the specified
    '''   layer.
    ''' <para>
    '''   The content is displayed only when the layer is active on the
    '''   screen (and not masked by other overlapping layers).
    ''' </para>
    ''' </summary>
    ''' <param name="layerId">
    '''   the identifier of the layer (a number in range 0..layerCount-1)
    ''' </param>
    ''' <returns>
    '''   an <c>YDisplayLayer</c> object
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns <c>Nothing</c>.
    ''' </para>
    '''/
    Public Overridable Function get_displayLayer(layerId As Integer) As YDisplayLayer
      Dim layercount As Integer = 0
      Dim idx As Integer = 0
      layercount = Me.get_layerCount()
      If Not((layerId >= 0) AndAlso (layerId < layercount)) Then
        me._throw(YAPI.INVALID_ARGUMENT, "invalid DisplayLayer index")
        return Nothing
      end if
      If (Me._allDisplayLayers.Count = 0) Then
        idx = 0
        While (idx < layercount)
          Me._allDisplayLayers.Add(New YDisplayLayer(Me, idx))
          idx = idx + 1
        End While
      End If
      Return Me._allDisplayLayers(layerId)
    End Function

    '''*
    ''' <summary>
    '''   Returns a color image with the current content of the display.
    ''' <para>
    '''   The image is returned as a binary object, where each byte represents a pixel,
    '''   from left to right and from top to bottom. The palette used to map byte
    '''   values to RGB colors is filled into the list provided as argument.
    '''   In all cases, the first palette entry (value 0) corresponds to the
    '''   screen default background color.
    '''   The image dimensions are given by the display width and height.
    ''' </para>
    ''' </summary>
    ''' <param name="palette">
    '''   a list to be filled with the image palette
    ''' </param>
    ''' <returns>
    '''   a binary object if the call succeeds.
    ''' </returns>
    ''' <para>
    '''   On failure, throws an exception or returns an empty binary object.
    ''' </para>
    '''/
    Public Overridable Function readDisplay(palette As List(Of Integer)) As Byte()
      Dim zipmap As Byte() = New Byte(){}
      Dim zipsize As Integer = 0
      Dim zipwidth As Integer = 0
      Dim zipheight As Integer = 0
      Dim ziprotate As Integer = 0
      Dim zipcolors As Integer = 0
      Dim zipcol As Integer = 0
      Dim zipbits As Integer = 0
      Dim zipmask As Integer = 0
      Dim srcpos As Integer = 0
      Dim endrun As Integer = 0
      Dim srcpat As Integer = 0
      Dim srcbit As Integer = 0
      Dim srcval As Integer = 0
      Dim srcx As Integer = 0
      Dim srcy As Integer = 0
      Dim srci As Integer = 0
      Dim pixmap As Byte() = New Byte(){}
      Dim pixcount As Integer = 0
      Dim pixval As Integer = 0
      Dim pixpos As Integer = 0
      Dim rotmap As Byte() = New Byte(){}
      ReDim pixmap(0-1)
      REM // Check if the display firmware has autoInvertDelay and pixels.bin support

      If (Me.get_autoInvertDelay() < 0) Then
        REM // Old firmware, use uncompressed GIF output to rebuild pixmap
        zipmap = Me._download("display.gif")
        zipsize = (zipmap).Length
        If (zipsize = 0) Then
          Return pixmap
        End If
        If Not(zipsize >= 32) Then
          me._throw(YAPI.IO_ERROR, "not a GIF image")
          return pixmap
        end if
        If Not((zipmap(0) = 71) AndAlso (zipmap(2) = 70)) Then
          me._throw(YAPI.INVALID_ARGUMENT, "not a GIF image")
          return pixmap
        end if
        zipwidth = zipmap(6) + 256 * zipmap(7)
        zipheight = zipmap(8) + 256 * zipmap(9)
        palette.Clear()
        zipcol = zipmap(13) * 65536 + zipmap(14) * 256 + zipmap(15)
        palette.Add(zipcol)
        zipcol = zipmap(16) * 65536 + zipmap(17) * 256 + zipmap(18)
        palette.Add(zipcol)
        pixcount = zipwidth * zipheight
        ReDim pixmap(pixcount-1)
        pixpos = 0
        srcpos = 30
        zipsize = zipsize - 2
        While (srcpos < zipsize)
          REM // load next run size
          endrun = srcpos + 1 + zipmap(srcpos)
          srcpos = srcpos + 1
          While (srcpos < endrun)
            srcval = zipmap(srcpos)
            srcpos = srcpos + 1
            srcbit = 8
            While (srcbit <> 0)
              If (srcbit < 3) Then
                srcval = srcval + (zipmap(srcpos) << srcbit)
                srcpos = srcpos + 1
              End If
              pixval = ((srcval) And (7))
              srcval = (srcval >> 3)
              If Not((pixval > 1) AndAlso (pixval <> 4)) Then
                me._throw(YAPI.INVALID_ARGUMENT, "unexpected encoding")
                return pixmap
              end if
              pixmap(pixpos) = Convert.ToByte(pixval And &HFF)
              pixpos = pixpos + 1
              srcbit = srcbit - 3
            End While
          End While
        End While
        Return pixmap
      End If
      REM // New firmware, use compressed pixels.bin
      zipmap = Me._download("pixels.bin")
      zipsize = (zipmap).Length
      If (zipsize = 0) Then
        Return pixmap
      End If
      If Not(zipsize >= 16) Then
        me._throw(YAPI.IO_ERROR, "not a pixmap")
        return pixmap
      end if
      If Not((zipmap(0) = 80) AndAlso (zipmap(2) = 88)) Then
        me._throw(YAPI.INVALID_ARGUMENT, "not a pixmap")
        return pixmap
      end if
      zipwidth = zipmap(4) + 256 * zipmap(5)
      zipheight = zipmap(6) + 256 * zipmap(7)
      ziprotate = zipmap(8)
      zipcolors = zipmap(9)
      palette.Clear()
      srcpos = 10
      srci = 0
      While (srci < zipcolors)
        zipcol = zipmap(srcpos) * 65536 + zipmap(srcpos+1) * 256 + zipmap(srcpos+2)
        palette.Add(zipcol)
        srcpos = srcpos + 3
        srci = srci + 1
      End While
      zipbits = 1
      While ((1 << zipbits) < zipcolors)
        zipbits = zipbits + 1
      End While
      zipmask = (1 << zipbits) - 1

      pixcount = zipwidth * zipheight
      ReDim pixmap(pixcount-1)
      srcx = 0
      srcy = 0
      srcval = 0
      While (srcpos < zipsize)
        REM // load next compression pattern byte
        srcpat = zipmap(srcpos)
        srcpos = srcpos + 1
        srcbit = 7
        While (srcbit >= 0)
          REM // get next bitmap byte
          If (((srcpat) And (128)) <> 0) Then
            srcval = zipmap(srcpos)
            srcpos = srcpos + 1
            If (zipbits > 1) Then
              srcval = (srcval << 8) + zipmap(srcpos)
              srcpos = srcpos + 1
            End If
          End If
          srcpat = (srcpat << 1)
          pixpos = srcy * zipwidth + srcx
          REM // produce 8 pixels
          srci = 7 * zipbits
          While (srci >= 0)
            pixval = (((srcval >> srci)) And (zipmask))
            pixmap(pixpos) = Convert.ToByte(pixval And &HFF)
            pixpos = pixpos + 1
            srci = srci - zipbits
          End While
          srcy = srcy + 1
          If (srcy >= zipheight) Then
            srcy = 0
            srcx = srcx + 8
            REM // drop last bytes if image is not a multiple of 8
            If (srcx >= zipwidth) Then
              srcbit = 0
            End If
          End If
          srcbit = srcbit - 1
        End While
      End While
      REM // rotate pixmap to match display orientation
      If (ziprotate = 0) Then
        Return pixmap
      End If
      If (((ziprotate) And (2)) <> 0) Then
        REM // rotate buffer 180 degrees by swapping pixels
        srcpos = 0
        pixpos = pixcount - 1
        While (srcpos < pixpos)
          pixval = pixmap(srcpos)
          pixmap(srcpos) = Convert.ToByte(pixmap(pixpos) And &HFF)
          pixmap(pixpos) = Convert.ToByte(pixval And &HFF)
          srcpos = srcpos + 1
          pixpos = pixpos - 1
        End While
      End If
      If (((ziprotate) And (1)) = 0) Then
        Return pixmap
      End If
      REM // rotate 90 ccw: first pixel is bottom left
      ReDim rotmap(pixcount-1)
      srcx = 0
      srcy = zipwidth - 1
      srcpos = 0
      While (srcpos < pixcount)
        pixval = pixmap(srcpos)
        pixpos = srcy * zipheight + srcx
        rotmap(pixpos) = Convert.ToByte(pixval And &HFF)
        srcy = srcy - 1
        If (srcy < 0) Then
          srcx = srcx + 1
          srcy = zipwidth - 1
        End If
        srcpos = srcpos + 1
      End While
      Return rotmap
    End Function

    Public Overridable Function gifEncode(pixmap As Byte(), palette As List(Of Integer), w As Integer, shortHdr As Boolean) As Byte()
      Dim minCodeSize As Integer = 0
      Dim LZW_CLRCODE As Integer = 0
      Dim LZW_ENDCODE As Integer = 0
      Dim LZW_1STCODE As Integer = 0
      Dim codeSize As Integer = 0
      Dim maxCode As Integer = 0
      Dim codes As List(Of Integer) = New List(Of Integer)()
      Dim nCodes As Integer = 0
      Dim pixmapSize As Integer = 0
      Dim dataStream As Byte() = New Byte(){}
      Dim blockStart As Integer = 0
      Dim blockEnd As Integer = 0
      Dim prevCode As Integer = 0
      Dim pixPos As Integer = 0
      Dim wrBits As Integer = 0
      Dim wrBitCnt As Integer = 0
      Dim outPos As Integer = 0
      Dim nextVal As Integer = 0
      Dim i As Integer = 0
      Dim hdrSize As Integer = 0
      Dim res As Byte() = New Byte(){}
      Dim h As Integer = 0

      If (palette.Count > 8) Then
        Me._throw(YAPI.INVALID_ARGUMENT, "Palette should have no more than 8 colors")
        ReDim res(0-1)
        Return res
      End If
      If (palette.Count <= 4) Then
        minCodeSize = 2
      Else
        minCodeSize = 3
      End If
      LZW_CLRCODE = (1 << minCodeSize)
      LZW_ENDCODE = LZW_CLRCODE + 1
      LZW_1STCODE = LZW_ENDCODE + 1
      codeSize = minCodeSize + 1
      maxCode = (1 << codeSize) - 1 - LZW_1STCODE
      codes.Clear()
      nCodes = 0
      pixmapSize = (pixmap).Length
      ReDim dataStream(((2 * pixmapSize) \ 3) + 8-1)
      outPos = 0
      wrBits = LZW_CLRCODE
      wrBitCnt = 3
      REM // prefetch first byte
      prevCode = pixmap(0)
      pixPos = 1
      While (pixPos < pixmapSize + 3)
        blockStart = outPos
        outPos = blockStart + 1
        blockEnd = blockStart + 256
        REM // flush any carry-over output byte from previous data sub-block
        While (wrBitCnt >= 8)
          dataStream(outPos) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
          outPos = outPos + 1
          wrBits = (wrBits >> 8)
          wrBitCnt = wrBitCnt - 8
        End While
        While ((outPos < blockEnd) AndAlso (pixPos < pixmapSize))
          REM // search for an existing code matching the running input segment
          REM // printf("[%d] ", rdBits >> 12)
          nextVal = ((prevCode) Or ((pixmap(pixPos) << 12)))
          pixPos = pixPos + 1
          If (prevCode < LZW_1STCODE) Then
            i = 0
          Else
            i = prevCode - LZW_ENDCODE
          End If
          While ((i < nCodes) AndAlso (codes(i) <> nextVal))
            i = i + 1
          End While
          If (i >= nCodes) Then
            REM // not found, emit prevCode and create new code
            wrBits = ((wrBits) Or ((prevCode << wrBitCnt)))
            wrBitCnt = wrBitCnt + codeSize
            If (nCodes <= maxCode) Then
              REM //fprintf(stderr, "#%d: #%d + %d\n", nextCode, nextVal & 63, nextVal >> 6)
              codes.Add(nextVal)
              nCodes = nCodes + 1
            Else
              codeSize = codeSize + 1
              If (codeSize <= 12) Then
                REM //fprintf(stderr, "#%d: #%d + %d\n", nextCode, nextVal & 63, nextVal >> 6)
                codes.Add(nextVal)
                nCodes = nCodes + 1
              Else
                wrBits = ((wrBits) Or ((LZW_CLRCODE << wrBitCnt)))
                wrBitCnt = wrBitCnt + codeSize
                codes.Clear()
                nCodes = 0
                codeSize = minCodeSize + 1
              End If
              maxCode = (1 << codeSize) - 1 - LZW_1STCODE
            End If
            REM // flush one (or two) codes to output stream
            While ((wrBitCnt >= 8) AndAlso (outPos < blockEnd))
              dataStream(outPos) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
              outPos = outPos + 1
              wrBits = (wrBits >> 8)
              wrBitCnt = wrBitCnt - 8
            End While
            prevCode = (nextVal >> 12)
          Else
            prevCode = i + LZW_1STCODE
          End If
        End While
        If (pixPos >= pixmapSize) Then
          If ((outPos < blockEnd) AndAlso (pixPos = pixmapSize)) Then
            REM // append code for last run
            wrBits = ((wrBits) Or ((prevCode << wrBitCnt)))
            wrBitCnt = wrBitCnt + codeSize
            While ((wrBitCnt >= 8) AndAlso (outPos < blockEnd))
              dataStream(outPos) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
              outPos = outPos + 1
              wrBits = (wrBits >> 8)
              wrBitCnt = wrBitCnt - 8
            End While
            pixPos = pixPos + 1
          End If
          If ((outPos < blockEnd) AndAlso (pixPos = pixmapSize + 1)) Then
            REM // append end code
            wrBits = ((wrBits) Or ((LZW_ENDCODE << wrBitCnt)))
            wrBitCnt = wrBitCnt + codeSize
            While ((wrBitCnt >= 8) AndAlso (outPos < blockEnd))
              dataStream(outPos) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
              outPos = outPos + 1
              wrBits = (wrBits >> 8)
              wrBitCnt = wrBitCnt - 8
            End While
            pixPos = pixPos + 1
          End If
          If ((outPos < blockEnd) AndAlso (pixPos = pixmapSize + 2)) Then
            REM // flush last 0-7 bits
            If (wrBitCnt > 0) Then
              dataStream(outPos) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
              outPos = outPos + 1
              wrBitCnt = 0
            End If
            pixPos = pixPos + 1
          End If
        End If
        dataStream(blockStart) = Convert.ToByte(outPos - (blockStart + 1) And &HFF)
      End While
      blockEnd = outPos
      REM // Now write final buffer
      hdrSize = 24 + LZW_CLRCODE * 3
      ReDim res(hdrSize + outPos + 2-1)
      REM // GIF89a header
      res(&H00) = Convert.ToByte(&H47 And &HFF)
      res(&H01) = Convert.ToByte(&H49 And &HFF)
      res(&H02) = Convert.ToByte(&H46 And &HFF)
      res(&H03) = Convert.ToByte(&H38 And &HFF)
      res(&H04) = Convert.ToByte(&H39 And &HFF)
      res(&H05) = Convert.ToByte(&H61 And &HFF)
      REM // Logical screen descriptor
      h = (((pixmap).Length) \ w)
      res(&H06) = Convert.ToByte(((w) And (&Hff)) And &HFF)
      res(&H07) = Convert.ToByte((w >> 8) And &HFF)
      res(&H08) = Convert.ToByte(((h) And (&Hff)) And &HFF)
      res(&H09) = Convert.ToByte((h >> 8) And &HFF)
      res(&H0a) = Convert.ToByte(&Hf0 + minCodeSize - 1 And &HFF)
      res(&H0b) = Convert.ToByte(0 And &HFF)
      res(&H0c) = Convert.ToByte(0 And &HFF)
      REM // Palette
      outPos = &H0d
      i = 0
      While (i < LZW_CLRCODE)
        If (i < palette.Count) Then
          wrBits = palette(i)
          res(outPos) = Convert.ToByte((((wrBits >> 16)) And (&Hff)) And &HFF)
          res(outPos + 1) = Convert.ToByte((((wrBits >> 8)) And (&Hff)) And &HFF)
          res(outPos + 2) = Convert.ToByte(((wrBits) And (&Hff)) And &HFF)
        End If
        outPos = outPos + 3
        i = i + 1
      End While
      REM // Image descriptor
      res(outPos) = Convert.ToByte(&H2c And &HFF)
      res(outPos + 5) = Convert.ToByte(((w) And (&Hff)) And &HFF)
      res(outPos + 6) = Convert.ToByte((w >> 8) And &HFF)
      res(outPos + 7) = Convert.ToByte(((h) And (&Hff)) And &HFF)
      res(outPos + 8) = Convert.ToByte((h >> 8) And &HFF)
      outPos = outPos + 10
      REM // Prepare to append Image data
      res(outPos) = Convert.ToByte(minCodeSize And &HFF)
      i = 0
      While (i < blockEnd)
        outPos = outPos + 1
        res(outPos) = Convert.ToByte(dataStream(i) And &HFF)
        i = i + 1
      End While
      REM // Append zero-block and trailer
      outPos = outPos + 1
      res(outPos) = Convert.ToByte(0 And &HFF)
      outPos = outPos + 1
      res(outPos) = Convert.ToByte(&H3b And &HFF)
      Return res
    End Function


    '''*
    ''' <summary>
    '''   Continues the enumeration of displays started using <c>yFirstDisplay()</c>.
    ''' <para>
    '''   Caution: You can't make any assumption about the returned displays order.
    '''   If you want to find a specific a display, use <c>Display.findDisplay()</c>
    '''   and a hardwareID or a logical name.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a pointer to a <c>YDisplay</c> object, corresponding to
    '''   a display currently online, or a <c>Nothing</c> pointer
    '''   if there are no more displays to enumerate.
    ''' </returns>
    '''/
    Public Function nextDisplay() As YDisplay
      Dim hwid As String = ""
      If (YISERR(_nextFunction(hwid))) Then
        Return Nothing
      End If
      If (hwid = "") Then
        Return Nothing
      End If
      Return YDisplay.FindDisplay(hwid)
    End Function

    '''*
    ''' <summary>
    '''   Starts the enumeration of displays currently accessible.
    ''' <para>
    '''   Use the method <c>YDisplay.nextDisplay()</c> to iterate on
    '''   next displays.
    ''' </para>
    ''' </summary>
    ''' <returns>
    '''   a pointer to a <c>YDisplay</c> object, corresponding to
    '''   the first display currently online, or a <c>Nothing</c> pointer
    '''   if there are none.
    ''' </returns>
    '''/
    Public Shared Function FirstDisplay() As YDisplay
      Dim v_fundescr(1) As YFUN_DESCR
      Dim dev As YDEV_DESCR
      Dim neededsize, err As Integer
      Dim serial, funcId, funcName, funcVal As String
      Dim errmsg As String = ""
      Dim size As Integer = Marshal.SizeOf(v_fundescr(0))
      Dim p As IntPtr = Marshal.AllocHGlobal(Marshal.SizeOf(v_fundescr(0)))

      err = yapiGetFunctionsByClass("Display", 0, p, size, neededsize, errmsg)
      Marshal.Copy(p, v_fundescr, 0, 1)
      Marshal.FreeHGlobal(p)

      If (YISERR(err) Or (neededsize = 0)) Then
        Return Nothing
      End If
      serial = ""
      funcId = ""
      funcName = ""
      funcVal = ""
      errmsg = ""
      If (YISERR(yapiGetFunctionInfo(v_fundescr(0), dev, serial, funcId, funcName, funcVal, errmsg))) Then
        Return Nothing
      End If
      Return YDisplay.FindDisplay(serial + "." + funcId)
    End Function

    REM --- (end of generated code: YDisplay public methods declaration)

  End Class

  REM --- (generated code: YDisplay functions)

  '''*
  ''' <summary>
  '''   Retrieves a display for a given identifier.
  ''' <para>
  '''   The identifier can be specified using several formats:
  ''' </para>
  ''' <para>
  ''' </para>
  ''' <para>
  '''   - FunctionLogicalName
  ''' </para>
  ''' <para>
  '''   - ModuleSerialNumber.FunctionIdentifier
  ''' </para>
  ''' <para>
  '''   - ModuleSerialNumber.FunctionLogicalName
  ''' </para>
  ''' <para>
  '''   - ModuleLogicalName.FunctionIdentifier
  ''' </para>
  ''' <para>
  '''   - ModuleLogicalName.FunctionLogicalName
  ''' </para>
  ''' <para>
  ''' </para>
  ''' <para>
  '''   This function does not require that the display is online at the time
  '''   it is invoked. The returned object is nevertheless valid.
  '''   Use the method <c>YDisplay.isOnline()</c> to test if the display is
  '''   indeed online at a given time. In case of ambiguity when looking for
  '''   a display by logical name, no error is notified: the first instance
  '''   found is returned. The search is performed first by hardware name,
  '''   then by logical name.
  ''' </para>
  ''' <para>
  '''   If a call to this object's is_online() method returns FALSE although
  '''   you are certain that the matching device is plugged, make sure that you did
  '''   call registerHub() at application initialization time.
  ''' </para>
  ''' <para>
  ''' </para>
  ''' </summary>
  ''' <param name="func">
  '''   a string that uniquely characterizes the display, for instance
  '''   <c>YD128X32.display</c>.
  ''' </param>
  ''' <returns>
  '''   a <c>YDisplay</c> object allowing you to drive the display.
  ''' </returns>
  '''/
  Public Function yFindDisplay(ByVal func As String) As YDisplay
    Return YDisplay.FindDisplay(func)
  End Function

  '''*
  ''' <summary>
  '''   Starts the enumeration of displays currently accessible.
  ''' <para>
  '''   Use the method <c>YDisplay.nextDisplay()</c> to iterate on
  '''   next displays.
  ''' </para>
  ''' </summary>
  ''' <returns>
  '''   a pointer to a <c>YDisplay</c> object, corresponding to
  '''   the first display currently online, or a <c>Nothing</c> pointer
  '''   if there are none.
  ''' </returns>
  '''/
  Public Function yFirstDisplay() As YDisplay
    Return YDisplay.FirstDisplay()
  End Function


  REM --- (end of generated code: YDisplay functions)


End Module
